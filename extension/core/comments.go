package core

import (
	"encoding/json"
	"strings"

	"github.com/xuri/excelize/v2"
)

type commentJSON struct {
	Cell   string `json:"cell"`
	Author string `json:"author"`
	Text   string `json:"text"`
}

// CommentsJSON returns the sheet's comments as a JSON list of
// {cell, author, text}, queued ones included.
func (w *Workbook) CommentsJSON(sheet string) (string, error) {
	w.mu.Lock()
	defer w.mu.Unlock()
	if w.closed {
		return "", errClosed
	}
	st, err := w.state(sheet)
	if err != nil {
		return "", err
	}
	out := []commentJSON{}
	if !st.random() {
		// answered from the pending queue: no degrade mid-write
		at := map[string]int{}
		for _, op := range st.pending {
			if op.kind != opComment {
				continue
			}
			c := commentJSON{Cell: op.ref, Author: op.s1, Text: op.s2}
			if i, ok := at[op.ref]; ok {
				out[i] = c
				continue
			}
			at[op.ref] = len(out)
			out = append(out, c)
		}
	} else {
		list, err := w.f.GetComments(sheet)
		if err != nil {
			return "", err
		}
		for _, c := range list {
			var text strings.Builder
			text.WriteString(c.Text)
			for _, run := range c.Paragraph {
				text.WriteString(run.Text)
			}
			out = append(out, commentJSON{Cell: c.Cell, Author: c.Author, Text: text.String()})
		}
	}
	encoded, err := json.Marshal(out)
	return string(encoded), err
}

// RemoveComment deletes the comment on a cell, if any.
func (w *Workbook) RemoveComment(sheet, cell string) error {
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
		return w.f.DeleteComment(sheet, cell)
	}
	kept := st.pending[:0]
	for _, op := range st.pending {
		if op.kind != opComment || op.ref != cell {
			kept = append(kept, op)
		}
	}
	st.pending = kept
	return nil
}

// shiftComments moves comments along with inserted or removed rows (byRow) or
// columns; excelize's own adjustment leaves them behind.
func (w *Workbook) shiftComments(sheet string, byRow bool, at, n int) error {
	list, err := w.f.GetComments(sheet)
	if err != nil {
		return err
	}
	var moved []excelize.Comment
	for _, c := range list {
		col, row, err := excelize.CellNameToCoordinates(c.Cell)
		if err != nil {
			return err
		}
		index := &col
		if byRow {
			index = &row
		}
		to, keep := shiftIndex(*index, at, n)
		if keep && to == *index {
			continue
		}
		if err := w.f.DeleteComment(sheet, c.Cell); err != nil {
			return err
		}
		if !keep {
			continue
		}
		*index = to
		if c.Cell, err = excelize.CoordinatesToCellName(col, row); err != nil {
			return err
		}
		moved = append(moved, c)
	}
	for _, c := range moved {
		if err := w.f.AddComment(sheet, c); err != nil {
			return err
		}
	}
	return nil
}

// CellExists reports whether a cell holds a value, a formula or a style.
func (w *Workbook) CellExists(sheet, cell string) (bool, error) {
	w.mu.Lock()
	defer w.mu.Unlock()
	if w.closed {
		return false, errClosed
	}
	st, err := w.state(sheet)
	if err != nil {
		return false, err
	}
	if err := w.ensureRandom(sheet, st); err != nil {
		return false, err
	}
	if v, err := w.f.GetCellValue(sheet, cell, excelize.Options{RawCellValue: true}); err != nil || v != "" {
		return v != "", err
	}
	if formula, err := w.f.GetCellFormula(sheet, cell); err != nil || formula != "" {
		return formula != "", err
	}
	id, err := w.f.GetCellStyle(sheet, cell)
	return id != 0, err
}
