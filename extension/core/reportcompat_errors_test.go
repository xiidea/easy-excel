package core

import (
	"errors"
	"path/filepath"
	"reflect"
	"strings"
	"testing"

	"github.com/xiidea/easy-excel/extension/compat"
	"github.com/xiidea/easy-excel/extension/limits"

	"github.com/xuri/excelize/v2"
)

// How the report operations fail: every error must reach the caller.

const sheet1XML = "xl/worksheets/sheet1.xml"

// randomBook has one row of text and is in random-access mode.
func randomBook(t *testing.T, vals ...any) *Workbook {
	t.Helper()
	w := newBook(t)
	must(t, w.WriteRows("Worksheet", 1, 1, [][]compat.Cell{mustCells(t, vals...)}))
	_, err := w.GetCell("Worksheet", "A1", GetRaw)
	must(t, err)
	return w
}

// orphan makes excelize lose the sheet while the workbook still tracks it.
func orphan(t *testing.T, w *Workbook) {
	t.Helper()
	must(t, w.f.SetSheetName("Worksheet", "Gone"))
}

// exhausted is a workbook saved while streaming whose reopening for random
// access no longer fits the memory budget.
func exhausted(t *testing.T) *Workbook {
	t.Helper()
	w := newBook(t)
	must(t, w.WriteRows("Worksheet", 1, 1, [][]compat.Cell{mustCells(t, "x")}))
	must(t, w.SaveXlsx(filepath.Join(t.TempDir(), "a.xlsx"), ""))
	est := w.estBytes
	w.estBytes = 1 << 40
	t.Cleanup(func() { w.estBytes = est })
	return w
}

func wantErr(t *testing.T, err error, contains string) {
	t.Helper()
	if err == nil || !strings.Contains(err.Error(), contains) {
		t.Errorf("error = %v, want one containing %q", err, contains)
	}
}

// reportOps are the operations that look a sheet up by name.
var reportOps = map[string]func(w *Workbook, sheet string) error{
	"SetColAutoSize":   func(w *Workbook, s string) error { return w.SetColAutoSize(s, 1, 1) },
	"ClearColAutoSize": func(w *Workbook, s string) error { return w.ClearColAutoSize(s, 1, 1) },
	"CommentsJSON":     func(w *Workbook, s string) error { _, err := w.CommentsJSON(s); return err },
	"RemoveComment":    func(w *Workbook, s string) error { return w.RemoveComment(s, "A1") },
	"CellExists":       func(w *Workbook, s string) error { _, err := w.CellExists(s, "A1"); return err },
	"ImagesJSON":       func(w *Workbook, s string) error { _, err := w.ImagesJSON(s); return err },
	"RemoveImages":     func(w *Workbook, s string) error { return w.RemoveImages(s, "A1") },
}

func TestReportOpsRejectClosedBooksAndUnknownSheets(t *testing.T) {
	for name, op := range reportOps {
		t.Run(name, func(t *testing.T) {
			w := newBook(t)
			wantErr(t, op(w, "Nope"), "does not exist")
			w.Close()
			if err := op(w, "Worksheet"); !errors.Is(err, errClosed) {
				t.Errorf("closed: %v", err)
			}
		})
	}
}

func TestReportOpsReportAnExhaustedMemoryBudget(t *testing.T) {
	for _, name := range []string{"RemoveComment", "CellExists", "RemoveImages"} {
		t.Run(name, func(t *testing.T) {
			if err := reportOps[name](exhausted(t), "Worksheet"); !errors.Is(err, limits.ErrOverloaded) {
				t.Errorf("error = %v, want ErrOverloaded", err)
			}
		})
	}
	w := exhausted(t)
	must(t, w.SetColAutoSize("Worksheet", 1, 1))
	if err := w.applyAutoSizes(); !errors.Is(err, limits.ErrOverloaded) {
		t.Errorf("applyAutoSizes = %v, want ErrOverloaded", err)
	}
}

// --- auto-size --------------------------------------------------------------

func TestAutoSizeColumnBounds(t *testing.T) {
	w := newBook(t)
	must(t, w.SetColAutoSize("Worksheet", 3, 1))
	if got := len(w.sheets["Worksheet"].autoCols); got != 3 {
		t.Errorf("a reversed range marked %d columns, want 3", got)
	}
	for _, c := range [][2]int{{0, 1}, {1, excelize.MaxColumns + 1}} {
		if err := w.SetColAutoSize("Worksheet", c[0], c[1]); !errors.Is(err, excelize.ErrColumnNumber) {
			t.Errorf("SetColAutoSize(%v) = %v", c, err)
		}
	}
}

func TestAutoSizeLeavesEmptyColumnsAlone(t *testing.T) {
	w := newBook(t)
	path := filepath.Join(t.TempDir(), "a.xlsx")
	must(t, w.WriteRows("Worksheet", 1, 1, [][]compat.Cell{mustCells(t, "abcdef", nil, "x"), mustCells(t, "a")}))
	must(t, w.SetColWidth("Worksheet", 2, 2, 30))
	must(t, w.SetColAutoSize("Worksheet", 1, 5))
	must(t, w.SaveXlsx(path, ""))
	wantWidth(t, colWidth(t, path, "A"), 8.141, "short rows do not matter")
	wantWidth(t, colWidth(t, path, "B"), 30, "nothing to measure")
	wantWidth(t, colWidth(t, path, "E"), colWidth(t, path, "Z"), "past the data")
}

func TestAutoSizeStackedTextIsOneGlyphWide(t *testing.T) {
	// 4 px for the stack plus one 8 px "n" of padding
	if got := (textMetrics{perChar: 8.26, scale: 1, size: 11, rotation: 255, padding: 8}).pixels("abcdef"); got != 12 {
		t.Errorf("stacked width = %v px, want 12", got)
	}
}

func TestAutoSizeScalesWithTheDefaultFont(t *testing.T) {
	width := func(spec compat.StyleSpec) float64 { return (&Workbook{defaultSpec: spec}).widthPerPixel() }
	const calibri11 = 9.140625 / 64
	wantWidth(t, width(nil), calibri11, "no default font")
	wantWidth(t, width(compat.StyleSpec{"font": map[string]any{"name": "Arial", "size": 10.0}}), calibri11, "Arial 10")
	wantWidth(t, width(compat.StyleSpec{"font": map[string]any{"name": "Calibri", "size": 22.0}}), calibri11/2, "Calibri 22")
}

func TestAutoSizeFailuresReachTheSave(t *testing.T) {
	sheetRow := func(t *testing.T, w *Workbook) reflect.Value {
		t.Helper()
		ws, ok := w.f.Sheet.Load(sheet1XML)
		if !ok {
			t.Fatal("sheet is not in memory")
		}
		return reflect.ValueOf(ws).Elem().FieldByName("SheetData").FieldByName("Row").Index(0)
	}
	for name, tc := range map[string]struct {
		damage func(t *testing.T, w *Workbook)
		want   string
	}{
		"missing sheet": {orphan, "does not exist"},
		"malformed merge": {func(t *testing.T, w *Workbook) {
			must(t, w.f.MergeCell("Worksheet", "B1", "C1"))
			ws, _ := w.f.Sheet.Load(sheet1XML)
			cells := reflect.ValueOf(ws).Elem().FieldByName("MergeCells").Elem().FieldByName("Cells")
			cells.Index(0).Elem().FieldByName("Ref").SetString("B1:?")
			// drop the parsed rectangle, as in a file read from disk
			fresh := reflect.New(cells.Index(0).Type().Elem())
			fresh.Elem().FieldByName("Ref").SetString("B1:?")
			cells.Index(0).Set(fresh)
		}, "?"},
		"malformed shared strings": {func(_ *testing.T, w *Workbook) {
			w.f.SharedStrings = nil
			w.f.Pkg.Store("xl/sharedStrings.xml", []byte("<sst><si"))
		}, "sst"},
		"row past the limit": {func(t *testing.T, w *Workbook) {
			sheetRow(t, w).FieldByName("R").SetInt(excelize.TotalRows + 1)
		}, excelize.ErrMaxRows.Error()},
		"unknown style": {func(t *testing.T, w *Workbook) {
			sheetRow(t, w).FieldByName("C").Index(0).FieldByName("S").SetInt(9999)
		}, "9999"},
	} {
		t.Run(name, func(t *testing.T) {
			w := randomBook(t, "abc", "d")
			must(t, w.SetColAutoSize("Worksheet", 1, 1))
			tc.damage(t, w)
			wantErr(t, w.SaveXlsx(filepath.Join(t.TempDir(), "a.xlsx"), ""), tc.want)
		})
	}
}

// --- comments ---------------------------------------------------------------

func TestQueuedCommentsIgnoreOtherQueuedWork(t *testing.T) {
	w := newBook(t)
	must(t, w.AutoFilter("Worksheet", "A1:B2"))
	must(t, w.SetComment("Worksheet", "B2", "QA", "note"))
	if got := commentsOf(t, w); len(got) != 1 || got["B2"] != "QA:note" {
		t.Errorf("comments = %v", got)
	}
}

func TestShiftCommentsFailures(t *testing.T) {
	book := func(t *testing.T, cell string) *Workbook {
		w := randomBook(t, "x")
		must(t, w.SetComment("Worksheet", cell, "QA", "note"))
		return w
	}
	t.Run("missing sheet", func(t *testing.T) {
		w := book(t, "B2")
		orphan(t, w)
		wantErr(t, w.shiftComments("Worksheet", true, 1, 1), "does not exist")
		_, err := w.CommentsJSON("Worksheet")
		wantErr(t, err, "does not exist")
	})
	t.Run("malformed cell", func(t *testing.T) {
		w := book(t, "B2")
		for _, c := range w.f.Comments {
			c.CommentList.Comment[0].Ref = "?"
		}
		wantErr(t, w.shiftComments("Worksheet", true, 1, 1), "?")
	})
	t.Run("past the last column", func(t *testing.T) {
		w := book(t, "XFD1")
		if err := w.shiftComments("Worksheet", false, 1, 1); !errors.Is(err, excelize.ErrColumnNumber) {
			t.Errorf("error = %v, want ErrColumnNumber", err)
		}
	})
	t.Run("cannot be deleted", func(t *testing.T) {
		w := book(t, "B2")
		clear(w.f.VMLDrawing)
		clear(w.f.DecodeVMLDrawing)
		w.f.Pkg.Store("xl/drawings/vmlDrawing1.vml", []byte("<xml><"))
		wantErr(t, w.shiftComments("Worksheet", true, 1, 1), "XML")
	})
	t.Run("cannot be added back", func(t *testing.T) {
		w := book(t, "B2")
		w.f.ContentTypes = nil
		w.f.Pkg.Store("[Content_Types].xml", []byte("<Types><"))
		wantErr(t, w.shiftComments("Worksheet", true, 1, 1), "Types")
	})
}

func TestCellExistsSeesAnUncalculatedFormula(t *testing.T) {
	w := randomBook(t, "x")
	must(t, w.f.SetCellFormula("Worksheet", "C1", "A1"))
	got, err := w.CellExists("Worksheet", "C1")
	must(t, err)
	if !got {
		t.Error("a formula without a cached value must count")
	}
}

// --- images -----------------------------------------------------------------

func TestImagesFailures(t *testing.T) {
	w := randomBook(t, "x")
	orphan(t, w)
	_, err := w.ImagesJSON("Worksheet")
	wantErr(t, err, "does not exist")
}

func TestDistinctKeepsFirstSeenOrder(t *testing.T) {
	if got := distinct([]string{"B2", "A1", "B2"}); !reflect.DeepEqual(got, []string{"B2", "A1"}) {
		t.Errorf("distinct = %v", got)
	}
}

// --- layered styles ---------------------------------------------------------

func TestColumnStylesLayerInRandomAccessMode(t *testing.T) {
	path := filepath.Join(t.TempDir(), "a.xlsx")
	w := randomBook(t, "a", "b", "c")
	must(t, w.ApplyStyle("Worksheet", "A2:A4", `{"font":{"italic":true}}`)) // below the data
	must(t, w.ApplyStyle("Worksheet", "A:B", `{"font":{"bold":true}}`))
	must(t, w.ApplyStyle("Worksheet", "A1:A3", `{"font":{"size":20}}`)) // covers the column style too
	must(t, w.SaveXlsx(path, ""))
	f := reopen(t, path)
	a1, a2, b1, c1 := cellStyle(t, f, "Worksheet", "A1"), cellStyle(t, f, "Worksheet", "A2"), cellStyle(t, f, "Worksheet", "B1"), cellStyle(t, f, "Worksheet", "C1")
	if !a1.Font.Bold || a1.Font.Italic || a1.Font.Size != 20 {
		t.Errorf("A1 font = %+v", a1.Font)
	}
	if !a2.Font.Bold || !a2.Font.Italic || a2.Font.Size != 20 {
		t.Errorf("A2 font = %+v", a2.Font)
	}
	if !b1.Font.Bold || b1.Font.Size == 20 {
		t.Errorf("B1 font = %+v", b1.Font)
	}
	if c1.Font != nil && c1.Font.Bold {
		t.Errorf("C1 font = %+v", c1.Font)
	}
}

func TestStylesSeparatedByEmptyRowsLeaveTheGapAlone(t *testing.T) {
	w := newBook(t)
	must(t, w.WriteRows("Worksheet", 1, 1, [][]compat.Cell{mustCells(t, "x"), mustCells(t, "y")}))
	must(t, w.ApplyStyle("Worksheet", "A1", `{"font":{"bold":true}}`))
	must(t, w.ApplyStyle("Worksheet", "A8", `{"font":{"bold":true}}`))
	for cell, want := range map[string]bool{"A1": true, "A2": true, "A5": false, "A8": true} {
		got, err := w.CellExists("Worksheet", cell)
		must(t, err)
		if got != want {
			t.Errorf("CellExists(%s) = %v", cell, got)
		}
	}
}

func TestColumnStyleOnAnEmptySheetCreatesNoCells(t *testing.T) {
	w := newBook(t)
	_, err := w.CellExists("Worksheet", "A1")
	must(t, err)
	must(t, w.ApplyStyle("Worksheet", "B:B", `{"font":{"bold":true}}`))
	rows, err := w.f.GetRows("Worksheet")
	must(t, err)
	if len(rows) != 0 {
		t.Errorf("rows = %v", rows)
	}
}

func TestStyleFailuresReachTheCaller(t *testing.T) {
	for _, ref := range []string{"A1", "A1:B2", "A:A"} {
		w := randomBook(t, "x")
		orphan(t, w)
		wantErr(t, w.ApplyStyle("Worksheet", ref, `{"font":{"bold":true}}`), "does not exist")
	}
	// two runs in one band: the first already fails
	w := randomBook(t, "x")
	must(t, w.ApplyStyle("Worksheet", "A1", `{"font":{"italic":true}}`))
	orphan(t, w)
	wantErr(t, w.ApplyStyle("Worksheet", "A1:B1", `{"font":{"bold":true}}`), "does not exist")

	// an oversized font is only refused by excelize, when the style is built
	w = randomBook(t, "x")
	wantErr(t, w.ApplyStyle("Worksheet", "A1", `{"font":{"size":1000}}`), "font size")

	// queued while streaming, the same failure surfaces at the replay
	w = newBook(t)
	must(t, w.WriteRows("Worksheet", 1, 1, [][]compat.Cell{mustCells(t, "x")}))
	must(t, w.ApplyStyle("Worksheet", "A1", `{"font":{"size":1000}}`))
	_, err := w.CellExists("Worksheet", "A1")
	wantErr(t, err, "font size")
}
