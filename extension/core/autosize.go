package core

import (
	"math"
	"sort"
	"strings"
	"unicode/utf8"

	"github.com/xuri/excelize/v2"
)

// Column auto-size. SetColAutoSize only records the column: every recorded
// column of a sheet is measured in one scan when the workbook is saved, as
// PhpSpreadsheet does. Measuring at the call cost one full scan per column
// and missed rows written later.

// SetColAutoSize marks columns for save-time width fitting (COMPAT.md
// divergence 10). It overrides a width set earlier.
func (w *Workbook) SetColAutoSize(sheet string, c1, c2 int) error {
	return w.markAutoSize(sheet, c1, c2, true)
}

// ClearColAutoSize undoes SetColAutoSize; the columns keep their set width.
func (w *Workbook) ClearColAutoSize(sheet string, c1, c2 int) error {
	return w.markAutoSize(sheet, c1, c2, false)
}

func (w *Workbook) markAutoSize(sheet string, c1, c2 int, on bool) error {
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
	if c1 < 1 || c2 > excelize.MaxColumns {
		return excelize.ErrColumnNumber
	}
	st.setAutoSize(c1, c2, on)
	return nil
}

func (st *sheetState) setAutoSize(c1, c2 int, on bool) {
	for c := c1; c <= c2; c++ {
		if !on {
			delete(st.autoCols, c)
			continue
		}
		if st.autoCols == nil {
			st.autoCols = map[int]bool{}
		}
		st.autoCols[c] = true
	}
}

// shiftAutoSize keeps the marks on their columns when n columns are inserted
// before (n > 0) or removed from (n < 0) position col.
func (st *sheetState) shiftAutoSize(col, n int) {
	shifted := make(map[int]bool, len(st.autoCols))
	for c := range st.autoCols {
		if to, ok := shiftIndex(c, col, n); ok {
			shifted[to] = true
		}
	}
	st.autoCols = shifted
}

// shiftIndex maps a 1-based row or column through an insertion (n > 0) or a
// removal (n < 0) at position at; ok is false when it was removed.
func shiftIndex(i, at, n int) (to int, ok bool) {
	if i < at {
		return i, true
	}
	if n < 0 && i < at-n {
		return 0, false
	}
	return i + n, true
}

// applyAutoSizes fits every marked column; the workbook must be in
// random-access mode with its queued work applied.
func (w *Workbook) applyAutoSizes() error {
	for sheet, st := range w.sheets {
		if len(st.autoCols) == 0 {
			continue
		}
		if err := w.mutable(); err != nil {
			return err
		}
		if err := w.autoSizeSheet(sheet, st); err != nil {
			return err
		}
	}
	return nil
}

// mergedRows is the part of one merged range that lies in one column.
type mergedRows struct {
	r1, r2 int
	// a one-column-wide merge still shows its top cell in that column
	vertical bool
}

// autoSizeSheet measures the marked columns in one pass over the rows. Cells
// inside merged ranges are skipped, like PhpSpreadsheet — a merged title must
// not stretch its first column — except the top cell of a vertical merge.
func (w *Workbook) autoSizeSheet(sheet string, st *sheetState) error {
	merges, err := w.mergesByColumn(sheet, st.autoCols)
	if err != nil {
		return err
	}
	cols := make([]int, 0, len(st.autoCols))
	for c := range st.autoCols {
		cols = append(cols, c)
	}
	sort.Ints(cols)

	rows, err := w.f.Rows(sheet)
	if err != nil {
		return err
	}
	defer rows.Close()
	widest := make([]float64, len(cols))
	metrics := map[int]textMetrics{}
	for row := 1; rows.Next(); row++ {
		values, err := rows.Columns()
		if err != nil {
			return err
		}
		for i, c := range cols {
			if c > len(values) {
				break
			}
			if values[c-1] == "" {
				continue
			}
			pending := merges[c]
			for len(pending) > 0 && pending[0].r2 < row {
				pending = pending[1:]
			}
			merges[c] = pending
			if len(pending) > 0 && pending[0].r1 <= row && !(pending[0].vertical && pending[0].r1 == row) {
				continue
			}
			axis, err := excelize.CoordinatesToCellName(c, row)
			if err != nil {
				return err
			}
			id, err := w.f.GetCellStyle(sheet, axis)
			if err != nil {
				return err
			}
			m, ok := metrics[id]
			if !ok {
				if m, err = w.textMetrics(id); err != nil {
					return err
				}
				metrics[id] = m
			}
			widest[i] = max(widest[i], m.pixels(values[c-1]))
		}
	}
	if err := rows.Error(); err != nil {
		return err
	}
	for i, px := range widest {
		if px == 0 {
			continue
		}
		width := min(math.Round(px*w.widthPerPixel()*1000)/1000, 254)
		if err := w.fSetColWidth(sheet, colWidthOp{c1: cols[i], c2: cols[i], width: width}); err != nil {
			return err
		}
	}
	return nil
}

func (w *Workbook) mergesByColumn(sheet string, wanted map[int]bool) (map[int][]mergedRows, error) {
	merged, err := w.f.GetMergeCells(sheet)
	if err != nil {
		return nil, err
	}
	out := map[int][]mergedRows{}
	for _, m := range merged {
		c1, r1, err1 := excelize.CellNameToCoordinates(m.GetStartAxis())
		c2, r2, err2 := excelize.CellNameToCoordinates(m.GetEndAxis())
		if err1 != nil || err2 != nil {
			continue
		}
		for c := c1; c <= c2; c++ {
			if wanted[c] {
				out[c] = append(out[c], mergedRows{r1: r1, r2: r2, vertical: c1 == c2})
			}
		}
	}
	for _, list := range out {
		sort.Slice(list, func(i, j int) bool { return list[i].r1 < list[j].r1 })
	}
	return out, nil
}

// textMetrics is what PhpSpreadsheet's Shared\Font approximation needs from a
// cell style.
type textMetrics struct {
	perChar, scale float64 // pixels per character at the reference size; size ratio
	size           float64
	rotation       int
	padding        float64 // the "n" glyphs Excel leaves around the text
}

func (w *Workbook) textMetrics(styleID int) (textMetrics, error) {
	style, err := w.f.GetStyle(styleID)
	if err != nil {
		return textMetrics{}, err
	}
	name, size := "Calibri", 11.0
	if style.Font != nil {
		if style.Font.Family != "" {
			name = style.Font.Family
		}
		if style.Font.Size > 0 {
			size = style.Font.Size
		}
	}
	m := textMetrics{perChar: 8.26, scale: size / 11, size: size}
	if name == "Arial" || name == "Verdana" {
		m.perChar, m.scale = 8, size/10
	}
	pad := 1
	if a := style.Alignment; a != nil {
		indent := a.Indent
		if a.Horizontal == "center" {
			indent++
		}
		pad += 2 * indent
		m.rotation = a.TextRotation
	}
	m.padding = m.line(pad)
	return m, nil
}

func (m textMetrics) line(chars int) float64 {
	return math.Trunc(math.Trunc(m.perChar*float64(chars)) * m.scale)
}

// pixels is the width of the widest line of text, padding included.
func (m textMetrics) pixels(text string) float64 {
	widest := 0.0
	for _, line := range strings.Split(text, "\n") {
		px := m.line(utf8.RuneCountInString(line))
		switch {
		case m.rotation == 255: // stacked
			px = 4
		case m.rotation != 0:
			rad := float64(m.rotation) * math.Pi / 180
			px = math.Trunc(math.Abs(px*math.Cos(rad)) + m.size*math.Abs(math.Sin(rad))/5)
		}
		widest = max(widest, px+m.padding)
	}
	return widest
}

// widthPerPixel converts pixels to column width units for the workbook's
// default font, extrapolating from Calibri 11 (64 px = 9.140625 units).
func (w *Workbook) widthPerPixel() float64 {
	const calibri11 = 9.140625 / 64
	font, _ := w.defaultSpec["font"].(map[string]any)
	name, _ := font["name"].(string)
	size, ok := font["size"].(float64)
	if !ok || size <= 0 || (name == "Arial" && size == 10) {
		return calibri11
	}
	return calibri11 * 11 / size
}
