package core

import (
	"bytes"
	"encoding/binary"
	"fmt"
	"math"
	"slices"
	"strconv"
	"strings"

	"github.com/xuri/excelize/v2"

	"github.com/xiidea/easy-excel/extension/compat"
)

// Phase-2 structure & styling (PLAN.md §5). Ops are recorded in per-sheet
// logs so the streaming write path survives the common report pattern
// (style the header, set widths, freeze panes, then bulk-write rows):
//
//   - cell styles and row heights queued before their rows are written are
//     inlined into the StreamWriter rows (zero degrade);
//   - column widths, freeze panes and merges queued before streaming starts
//     are applied through the StreamWriter's native support;
//   - everything excelize cannot stream (auto-filter, auto-size, hyperlinks,
//     comments, page setup, styles on already-streamed cells) stays queued
//     and is replayed after the one-time degrade — triggered by the first
//     read, or deferred all the way to save.
//
// Replay is idempotent: entries are marked done and the log is kept so later
// styles merge over earlier ones (PhpSpreadsheet's partial-style layering).

type styleEntry struct {
	r1, c1, r2, c2 int // rect; r2 == 0 means a full column (unbounded rows)
	spec           compat.StyleSpec
	inline         bool // rows were still unwritten when queued → streamable
	done           bool
}

type heightEntry struct {
	height float64
	done   bool
}

type opKind byte

const (
	opAutoFilter opKind = iota
	opHyperlink
	opComment
	opPageSetup
	opValidation
	opConditional
	opImage
	opProtect
	opChart
	opUnmerge
	opSheetView
	opHeaderFooter
	opMargins
	opRichText
	opAutoFilterCols
	opDefaultRowHeight
	opDefaultColWidth
	opPageBreak
	opSelection
	opSparkline
	opPivotTables
)

type pendingOp struct {
	kind        opKind
	ref, s1, s2 string
	a, b, c     int
}

type colWidthOp struct {
	c1, c2 int
	width  float64
}

// rectOf parses "A1", "A1:C3", "C" or "C:E" into a normalized rect.
// Full-column refs return r2 == 0.
func rectOf(ref string) (r1, c1, r2, c2 int, err error) {
	parts := strings.SplitN(ref, ":", 2)
	isCol := func(s string) bool {
		for _, ch := range s {
			if ch < 'A' || ch > 'Z' {
				return false
			}
		}
		return s != ""
	}
	if isCol(parts[0]) {
		c1, err = excelize.ColumnNameToNumber(parts[0])
		if err != nil {
			return
		}
		c2 = c1
		if len(parts) == 2 {
			if !isCol(parts[1]) {
				err = fmt.Errorf("easy-excel: invalid range %q", ref)
				return
			}
			if c2, err = excelize.ColumnNameToNumber(parts[1]); err != nil {
				return
			}
		}
		if c2 < c1 {
			c1, c2 = c2, c1
		}
		return 1, c1, 0, c2, nil
	}
	c1, r1, err = excelize.CellNameToCoordinates(parts[0])
	if err != nil {
		return
	}
	r2, c2 = r1, c1
	if len(parts) == 2 {
		if c2, r2, err = excelize.CellNameToCoordinates(parts[1]); err != nil {
			return
		}
	}
	if r2 < r1 {
		r1, r2 = r2, r1
	}
	if c2 < c1 {
		c1, c2 = c2, c1
	}
	return
}

func (e *styleEntry) containsRect(r1, c1, r2, c2 int) bool {
	if e.c1 > c1 || e.c2 < c2 {
		return false
	}
	if e.r2 == 0 {
		return e.r1 <= r1
	}
	return r2 != 0 && e.r1 <= r1 && e.r2 >= r2
}

func (e *styleEntry) containsCell(row, col int) bool {
	return e.c1 <= col && col <= e.c2 && e.r1 <= row && (e.r2 == 0 || row <= e.r2)
}

// random reports whether the sheet is past streaming (degraded or loaded).
func (st *sheetState) random() bool {
	return !st.eligible && st.sw == nil
}

func (st *sheetState) hasPendingWork() bool {
	if len(st.preWidths) > 0 || st.prePanes != nil || len(st.preMerges) > 0 || len(st.pending) > 0 || len(st.autoCols) > 0 || st.preDefault {
		return true
	}
	for i := range st.styleLog {
		e := &st.styleLog[i]
		if e.done {
			continue
		}
		// full-column inline styles were applied to every streamed cell;
		// styling cells that were never written is skipped (COMPAT.md)
		if e.inline && e.r2 == 0 && st.lastRow > 0 {
			continue
		}
		return true
	}
	for _, h := range st.rowHeights {
		if !h.done {
			return true
		}
	}
	return false
}

// --- public ops ---------------------------------------------------------------

// ApplyStyle layers a PhpSpreadsheet style array (JSON) onto a range.
// Streaming sheets queue it (inlined if the rows are still unwritten);
// random-access sheets apply immediately.
func (w *Workbook) ApplyStyle(sheet, ref, jsonSpec string) error {
	w.mu.Lock()
	defer w.mu.Unlock()
	if w.closed {
		return errClosed
	}
	st, err := w.state(sheet)
	if err != nil {
		return err
	}
	spec, err := compat.ParseStyleSpec(jsonSpec)
	if err != nil {
		return err
	}
	return w.applySpecLocked(sheet, st, ref, spec)
}

// applySpecLocked records (and, in random mode, applies) one style spec for a
// range; callers hold w.mu.
func (w *Workbook) applySpecLocked(sheet string, st *sheetState, ref string, spec compat.StyleSpec) error {
	r1, c1, r2, c2, err := rectOf(ref)
	if err != nil {
		return err
	}
	// validate eagerly so bad specs fail at the call site, not at save
	if _, err := compat.TranslateStyle(spec); err != nil {
		return err
	}
	e := styleEntry{r1: r1, c1: c1, r2: r2, c2: c2, spec: spec}
	if !st.random() {
		e.inline = r1 > st.lastRow
		st.styleLog = append(st.styleLog, e)
		return nil
	}
	if err := w.mutable(); err != nil {
		return err
	}
	st.styleLog = append(st.styleLog, e)
	return w.applyStyleEntries(sheet, st, []int{len(st.styleLog) - 1})
}

// SetColWidth sets the width of columns c1..c2 (1-based, inclusive).
func (w *Workbook) SetColWidth(sheet string, c1, c2 int, width float64) error {
	w.mu.Lock()
	defer w.mu.Unlock()
	if w.closed {
		return errClosed
	}
	st, err := w.state(sheet)
	if err != nil {
		return err
	}
	if c2 < c1 {
		c1, c2 = c2, c1
	}
	st.setAutoSize(c1, c2, false) // a later explicit width wins
	if !st.random() {
		st.preWidths = append(st.preWidths, colWidthOp{c1: c1, c2: c2, width: width})
		return nil
	}
	if err := w.mutable(); err != nil {
		return err
	}
	return w.fSetColWidth(sheet, colWidthOp{c1: c1, c2: c2, width: width})
}

// SetRowHeight sets one row's height; streamed-in-order rows carry it inline.
func (w *Workbook) SetRowHeight(sheet string, row int, height float64) error {
	w.mu.Lock()
	defer w.mu.Unlock()
	if w.closed {
		return errClosed
	}
	st, err := w.state(sheet)
	if err != nil {
		return err
	}
	if st.random() {
		if err := w.mutable(); err != nil {
			return err
		}
		return w.f.SetRowHeight(sheet, row, height)
	}
	if st.rowHeights == nil {
		st.rowHeights = make(map[int]*heightEntry)
	}
	st.rowHeights[row] = &heightEntry{height: height}
	if row <= st.lastRow {
		// row already streamed; replayed after the save-time degrade
		return nil
	}
	return nil
}

// SetDefaultRowHeight sets the sheet-wide default row height
// (sheetFormatPr defaultRowHeight + customHeight), matching
// Worksheet::getDefaultRowDimension()->setRowHeight(). Called before the
// first row it rides the worksheet props for free (the StreamWriter
// snapshots the preamble at the first written row); after that it queues a
// save-time op like any other mutation of already-written state.
func (w *Workbook) SetDefaultRowHeight(sheet string, height float64) error {
	return w.setSheetFormatProp(sheet, opDefaultRowHeight, height)
}

// SetDefaultColWidth sets the sheet-wide default column width
// (sheetFormatPr defaultColWidth), matching
// Worksheet::getDefaultColumnDimension()->setWidth(). Same pre-stream-free /
// post-stream-queued behavior as SetDefaultRowHeight.
func (w *Workbook) SetDefaultColWidth(sheet string, width float64) error {
	return w.setSheetFormatProp(sheet, opDefaultColWidth, width)
}

func (w *Workbook) setSheetFormatProp(sheet string, kind opKind, value float64) error {
	w.mu.Lock()
	defer w.mu.Unlock()
	if w.closed {
		return errClosed
	}
	st, err := w.state(sheet)
	if err != nil {
		return err
	}
	if !st.random() && st.lastRow == 0 {
		return w.applySheetFormatProp(sheet, kind, value)
	}
	if st.random() {
		if err := w.mutable(); err != nil {
			return err
		}
		return w.applySheetFormatProp(sheet, kind, value)
	}
	// mid-stream: the preamble is already snapshotted; replay at save
	st.pending = append(st.pending, pendingOp{kind: kind, s1: strconv.FormatFloat(value, 'f', -1, 64)})
	return nil
}

func (w *Workbook) applySheetFormatProp(sheet string, kind opKind, value float64) error {
	opts := &excelize.SheetPropsOptions{}
	switch kind {
	case opDefaultRowHeight:
		custom := true
		opts.DefaultRowHeight = &value
		opts.CustomHeight = &custom
	case opDefaultColWidth:
		opts.DefaultColWidth = &value
	}
	return w.f.SetSheetProps(sheet, opts)
}

// FreezePanes freezes rows above / columns left of topLeft ("" unfreezes),
// matching Worksheet::freezePane().
func (w *Workbook) FreezePanes(sheet, topLeft string) error {
	w.mu.Lock()
	defer w.mu.Unlock()
	if w.closed {
		return errClosed
	}
	st, err := w.state(sheet)
	if err != nil {
		return err
	}
	panes, err := panesFor(topLeft)
	if err != nil {
		return err
	}
	if !st.random() {
		st.prePanes = panes
		return nil
	}
	if err := w.mutable(); err != nil {
		return err
	}
	// Carry any selection the sheet already has: excelize keeps selection
	// inside the pane record, so writing fresh panes would discard a
	// setSelectedCells() made earlier (review item 4b — the mirror of the
	// case panesWithSelection handles).
	if existing, err := w.f.GetPanes(sheet); err == nil && len(existing.Selection) > 0 {
		panes.Selection = existing.Selection
		for i := range panes.Selection {
			panes.Selection[i].Pane = panes.ActivePane
		}
	}
	return w.f.SetPanes(sheet, panes)
}

func panesFor(topLeft string) (*excelize.Panes, error) {
	if topLeft == "" || topLeft == "A1" {
		return &excelize.Panes{Freeze: false, Split: false}, nil
	}
	col, row, err := excelize.CellNameToCoordinates(topLeft)
	if err != nil {
		return nil, err
	}
	active := "bottomRight"
	switch {
	case col == 1:
		active = "bottomLeft"
	case row == 1:
		active = "topRight"
	}
	return &excelize.Panes{
		Freeze:      true,
		XSplit:      col - 1,
		YSplit:      row - 1,
		TopLeftCell: topLeft,
		ActivePane:  active,
		Selection:   []excelize.Selection{{SQRef: topLeft, ActiveCell: topLeft, Pane: active}},
	}, nil
}

// AutoFilter records a save-time auto-filter for the range.
func (w *Workbook) AutoFilter(sheet, ref string) error {
	return w.queueOp(sheet, pendingOp{kind: opAutoFilter, ref: ref})
}

// SetHyperlink attaches an external (or "sheet://" internal) link to a cell.
func (w *Workbook) SetHyperlink(sheet, cell, url, tooltip string) error {
	return w.queueOp(sheet, pendingOp{kind: opHyperlink, ref: cell, s1: url, s2: tooltip})
}

// SetComment sets (replacing any previous) a plain-text comment on a cell.
func (w *Workbook) SetComment(sheet, cell, author, text string) error {
	return w.queueOp(sheet, pendingOp{kind: opComment, ref: cell, s1: author, s2: text})
}

// SetPageSetup applies print layout; empty / -1 arguments are left unchanged.
func (w *Workbook) SetPageSetup(sheet, orientation string, paperSize, fitToWidth, fitToHeight int) error {
	return w.queueOp(sheet, pendingOp{
		kind: opPageSetup, s1: orientation, a: paperSize, b: fitToWidth, c: fitToHeight,
	})
}

// SetDefinedName registers a workbook- or sheet-scoped defined name; this is
// workbook-level XML, safe in any mode.
func (w *Workbook) SetDefinedName(name, refersTo, scopeSheet string) error {
	w.mu.Lock()
	defer w.mu.Unlock()
	if w.closed {
		return errClosed
	}
	dn := excelize.DefinedName{Name: name, RefersTo: refersTo, Scope: scopeSheet}
	if err := w.f.SetDefinedName(&dn); err != nil {
		// match PhpSpreadsheet: re-adding a name replaces it
		if delErr := w.f.DeleteDefinedName(&dn); delErr != nil {
			return err
		}
		return w.f.SetDefinedName(&dn)
	}
	return nil
}

func (w *Workbook) queueOp(sheet string, op pendingOp) error {
	w.mu.Lock()
	defer w.mu.Unlock()
	if w.closed {
		return errClosed
	}
	st, err := w.state(sheet)
	if err != nil {
		return err
	}
	if st.random() {
		if err := w.mutable(); err != nil {
			return err
		}
		return w.applyOp(sheet, op)
	}
	st.pending = append(st.pending, op)
	return nil
}

// --- stream-side application ---------------------------------------------------

// applyPreOps pushes queued widths, panes, merges and the workbook default
// style through a fresh StreamWriter (all only accepted before the first row).
func (w *Workbook) applyPreOps(sw *excelize.StreamWriter, st *sheetState) error {
	if st.preDefault && w.defaultSpec != nil {
		id, err := w.styles.specID(w.f, w.defaultSpec)
		if err != nil {
			return err
		}
		if err := sw.SetColStyle(1, 16384, id); err != nil {
			return err
		}
		st.preDefault = false
	}
	for _, cw := range st.preWidths {
		if err := sw.SetColWidth(cw.c1, cw.c2, cw.width); err != nil {
			return err
		}
	}
	st.preWidths = nil
	if st.prePanes != nil {
		if err := sw.SetPanes(st.prePanes); err != nil {
			return err
		}
		st.prePanes = nil
	}
	for _, m := range st.preMerges {
		if err := sw.MergeCell(m[0], m[1]); err != nil {
			return err
		}
	}
	st.preMerges = nil
	return nil
}

// inlineStyler resolves the interned style ID for cells of streamed rows from
// the queued inline entries. Matched entry sets are encoded as a bitmask and
// memoized, and entries whose row span covers the whole batch are additionally
// cached per column — so the hot loop for the common case (header style +
// full-column formats) is two map hits, no allocations.
type inlineStyler struct {
	w       *Workbook
	st      *sheetState
	indices []int
	cache   map[uint64]int
	colIDs  map[int]int // per-column result when all entries are row-uniform
	uniform bool
}

func (w *Workbook) newInlineStyler(st *sheetState, batchMinRow, batchMaxRow int) *inlineStyler {
	var idx []int
	for i := range st.styleLog {
		if e := &st.styleLog[i]; e.inline && !e.done {
			idx = append(idx, i)
		}
	}
	if len(idx) == 0 || len(idx) > 64 {
		if len(idx) > 64 {
			// fall back to marking them non-inline; replayed at save
			for _, i := range idx {
				st.styleLog[i].inline = false
			}
		}
		return nil
	}
	s := &inlineStyler{w: w, st: st, indices: idx, cache: map[uint64]int{}, uniform: true}
	for _, i := range idx {
		e := &st.styleLog[i]
		inside := e.r1 <= batchMinRow && (e.r2 == 0 || e.r2 >= batchMaxRow)
		outside := e.r1 > batchMaxRow || (e.r2 != 0 && e.r2 < batchMinRow)
		if !inside && !outside {
			s.uniform = false
			break
		}
	}
	if s.uniform {
		s.colIDs = map[int]int{}
	}
	return s
}

func (s *inlineStyler) styleID(row, col int) (int, error) {
	if s.uniform {
		if id, ok := s.colIDs[col]; ok {
			return id, nil
		}
	}
	var mask uint64
	for bit, i := range s.indices {
		if s.st.styleLog[i].containsCell(row, col) {
			mask |= 1 << uint(bit)
		}
	}
	id := 0
	if mask != 0 {
		if cached, ok := s.cache[mask]; ok {
			id = cached
		} else {
			merged := s.w.foldBase()
			for bit, i := range s.indices {
				if mask&(1<<uint(bit)) != 0 {
					merged = compat.MergeSpec(merged, s.st.styleLog[i].spec)
				}
			}
			interned, err := s.w.styles.specID(s.w.f, merged)
			if err != nil {
				return 0, err
			}
			s.cache[mask] = interned
			id = interned
		}
	}
	if s.uniform {
		s.colIDs[col] = id
	}
	return id, nil
}

// markStreamed flags inline entries fully covered by streamed rows as done.
func (st *sheetState) markStreamed() {
	for i := range st.styleLog {
		e := &st.styleLog[i]
		if e.inline && !e.done && e.r2 != 0 && e.r2 <= st.lastRow {
			e.done = true
		}
	}
}

// --- replay (random-access application) -------------------------------------------

// replayAll applies every sheet's queued work; only valid once the whole
// workbook is in random-access mode (called from ensureRandom).
func (w *Workbook) replayAll() error {
	for name, st := range w.sheets {
		if err := w.replaySheet(name, st); err != nil {
			return err
		}
	}
	return nil
}

func (w *Workbook) replaySheet(sheet string, st *sheetState) error {
	if st.preDefault && w.defaultSpec != nil {
		if err := w.applyDefaultColStyle(sheet); err != nil {
			return err
		}
		st.preDefault = false
	}
	for _, cw := range st.preWidths {
		if err := w.fSetColWidth(sheet, cw); err != nil {
			return err
		}
	}
	st.preWidths = nil
	if st.prePanes != nil {
		if err := w.f.SetPanes(sheet, st.prePanes); err != nil {
			return err
		}
		st.prePanes = nil
	}
	for _, m := range st.preMerges {
		if err := w.f.MergeCell(sheet, m[0], m[1]); err != nil {
			return err
		}
	}
	st.preMerges = nil
	var queued []int
	for i := range st.styleLog {
		e := &st.styleLog[i]
		if e.done {
			continue
		}
		if e.inline && e.r2 == 0 && st.lastRow > 0 {
			e.done = true // streamed cells carry the style already
			continue
		}
		queued = append(queued, i)
	}
	if err := w.applyStyleEntries(sheet, st, queued); err != nil {
		return err
	}
	for row, h := range st.rowHeights {
		if h.done {
			continue
		}
		if err := w.f.SetRowHeight(sheet, row, h.height); err != nil {
			return err
		}
		h.done = true
	}
	ops := st.pending
	st.pending = nil
	for _, op := range ops {
		if err := w.applyOp(sheet, op); err != nil {
			return err
		}
	}
	return nil
}

// applyStyleEntries applies the given log entries (ascending indices) with
// PhpSpreadsheet's per-cell layering: each cell one of them covers gets the
// fold, in call order, of every logged entry that contains the cell.
//
// The set of entries covering a cell only changes where an entry starts or
// ends, so the sheet is walked in bands of rows between those edges and, in a
// band, in runs of columns. The cost follows the number of style calls, not
// the number of cells.
func (w *Workbook) applyStyleEntries(sheet string, st *sheetState, indices []int) error {
	if len(indices) == 0 {
		return nil
	}
	apply := make(map[int]bool, len(indices))
	for _, i := range indices {
		e := &st.styleLog[i]
		e.done = true
		apply[i] = true
		if e.r2 == 0 {
			// column default for rows written later; existing cells get
			// the exact pass below
			if err := w.applyFoldedRect(sheet, st, i, e.r1, e.c1, 0, e.c2); err != nil {
				return err
			}
		}
	}
	// the area to restyle; an unbounded entry reaches the last written row
	r1, c1, r2, c2 := excelize.TotalRows, excelize.MaxColumns, 0, 0
	for _, i := range indices {
		e := &st.styleLog[i]
		last := e.r2
		if last == 0 {
			last = st.maxRow
		}
		if last < e.r1 {
			continue
		}
		r1, c1, r2, c2 = min(r1, e.r1), min(c1, e.c1), max(r2, last), max(c2, e.c2)
	}
	if r2 == 0 {
		return nil
	}

	upTo := indices[len(indices)-1]
	starts, ends := map[int][]int{}, map[int][]int{} // row → entries
	edges := []int{r1, r2 + 1}
	if st.maxRow >= r1 && st.maxRow < r2 {
		edges = append(edges, st.maxRow+1)
	}
	for i := 0; i <= upTo; i++ {
		e := &st.styleLog[i]
		last := e.r2
		if last == 0 {
			last = r2
		}
		if e.r1 > r2 || last < r1 || e.c1 > c2 || e.c2 < c1 {
			continue
		}
		from, to := max(e.r1, r1), min(last, r2)+1
		starts[from] = append(starts[from], i)
		ends[to] = append(ends[to], i)
		edges = append(edges, from, to)
	}
	slices.Sort(edges)
	edges = slices.Compact(edges)

	var active []int // entries covering the current band, ascending
	styleIDs := map[string]int{}
	var key, prev []byte
	for b := 0; b+1 < len(edges); b++ {
		top, bottom := edges[b], edges[b+1]-1
		for _, i := range ends[top] {
			at, _ := slices.BinarySearch(active, i)
			active = slices.Delete(active, at, at+1)
		}
		for _, i := range starts[top] {
			at, _ := slices.BinarySearch(active, i)
			active = slices.Insert(active, at, i)
		}
		if len(active) == 0 {
			continue
		}
		flush := func(from, to int, set []byte) error {
			if len(set) == 0 {
				return nil
			}
			id, ok := styleIDs[string(set)]
			if !ok {
				merged := w.foldBase()
				for at := 0; at < len(set); at += 4 {
					merged = compat.MergeSpec(merged, st.styleLog[binary.BigEndian.Uint32(set[at:])].spec)
				}
				var err error
				if id, err = w.styles.specID(w.f, merged); err != nil {
					return err
				}
				styleIDs[string(set)] = id
			}
			tl, err := excelize.CoordinatesToCellName(from, top)
			if err != nil {
				return err
			}
			br, err := excelize.CoordinatesToCellName(to, bottom)
			if err != nil {
				return err
			}
			return w.f.SetCellStyle(sheet, tl, br, id)
		}
		// entries start and end at few columns, but a report is narrow
		// enough to look at each one
		left := math.MaxInt
		right := 0
		for _, i := range active {
			left, right = min(left, max(st.styleLog[i].c1, c1)), max(right, min(st.styleLog[i].c2, c2))
		}
		runStart := left
		prev = prev[:0]
		for col := left; col <= right; col++ {
			key = key[:0]
			wanted := false
			for _, i := range active {
				if e := &st.styleLog[i]; col >= e.c1 && col <= e.c2 {
					key = binary.BigEndian.AppendUint32(key, uint32(i))
					// a column entry alone creates no cells below the data
					wanted = wanted || (apply[i] && (e.r2 != 0 || top <= st.maxRow))
				}
			}
			if !wanted {
				key = key[:0] // already styled when its entries were applied
			}
			if !bytes.Equal(key, prev) {
				if err := flush(runStart, col-1, prev); err != nil {
					return err
				}
				runStart = col
				prev = append(prev[:0], key...)
			}
		}
		if err := flush(runStart, right, prev); err != nil {
			return err
		}
	}
	return nil
}

// applyFoldedRect sets the rect's style to the merge of every entry up to
// upTo (inclusive) that contains the rect.
func (w *Workbook) applyFoldedRect(sheet string, st *sheetState, upTo, r1, c1, r2, c2 int) error {
	merged := w.foldBase()
	for j := 0; j <= upTo; j++ {
		if p := &st.styleLog[j]; p.containsRect(r1, c1, r2, c2) {
			merged = compat.MergeSpec(merged, p.spec)
		}
	}
	id, err := w.styles.specID(w.f, merged)
	if err != nil {
		return err
	}
	if r2 == 0 {
		cn1, _ := excelize.ColumnNumberToName(c1)
		cn2, _ := excelize.ColumnNumberToName(c2)
		return w.f.SetColStyle(sheet, cn1+":"+cn2, id)
	}
	tl, err := excelize.CoordinatesToCellName(c1, r1)
	if err != nil {
		return err
	}
	br, err := excelize.CoordinatesToCellName(c2, r2)
	if err != nil {
		return err
	}
	return w.f.SetCellStyle(sheet, tl, br, id)
}

func (w *Workbook) fSetColWidth(sheet string, cw colWidthOp) error {
	c1, err := excelize.ColumnNumberToName(cw.c1)
	if err != nil {
		return err
	}
	c2, err := excelize.ColumnNumberToName(cw.c2)
	if err != nil {
		return err
	}
	return w.f.SetColWidth(sheet, c1, c2, cw.width)
}

func (w *Workbook) applyOp(sheet string, op pendingOp) error {
	switch op.kind {
	case opDefaultRowHeight, opDefaultColWidth:
		value, err := strconv.ParseFloat(op.s1, 64)
		if err != nil {
			return err
		}
		return w.applySheetFormatProp(sheet, op.kind, value)
	case opAutoFilter:
		tl, br, err := splitRange(op.ref)
		if err != nil {
			return err
		}
		return w.f.AutoFilter(sheet, tl+":"+br, nil)
	case opHyperlink:
		link, linkType := op.s1, "External"
		if strings.HasPrefix(link, "sheet://") {
			link, linkType = strings.TrimPrefix(link, "sheet://"), "Location"
		}
		var opts []excelize.HyperlinkOpts
		if op.s2 != "" {
			tip := op.s2
			opts = append(opts, excelize.HyperlinkOpts{Tooltip: &tip})
		}
		return w.f.SetCellHyperLink(sheet, op.ref, link, linkType, opts...)
	case opComment:
		_ = w.f.DeleteComment(sheet, op.ref) // replace semantics
		return w.f.AddComment(sheet, excelize.Comment{
			Cell:      op.ref,
			Author:    op.s1,
			Paragraph: []excelize.RichTextRun{{Text: op.s2}},
		})
	case opPageSetup:
		layout := excelize.PageLayoutOptions{}
		if op.s1 != "" {
			o := op.s1
			layout.Orientation = &o
		}
		if op.a > 0 {
			ps := op.a
			layout.Size = &ps
		}
		if op.b >= 0 {
			fw := op.b
			layout.FitToWidth = &fw
		}
		if op.c >= 0 {
			fh := op.c
			layout.FitToHeight = &fh
		}
		return w.f.SetPageLayout(sheet, &layout)
	}
	return w.applyOpPhase3(sheet, op)
}

// hasAnyPendingWork reports whether any sheet still has queued structure work
// (drives the save-time degrade decision).
func (w *Workbook) hasAnyPendingWork() bool {
	for _, st := range w.sheets {
		if st.hasPendingWork() {
			return true
		}
	}
	return false
}
