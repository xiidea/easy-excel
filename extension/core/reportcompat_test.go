package core

import (
	"bytes"
	"encoding/base64"
	"encoding/json"
	"fmt"
	"image"
	"image/png"
	"math"
	"math/rand"
	"os"
	"path/filepath"
	"testing"
	"time"

	"github.com/xiidea/easy-excel/extension/compat"

	"github.com/xuri/excelize/v2"
)

func newBook(t *testing.T) *Workbook {
	t.Helper()
	w, err := New(testEnv())
	if err != nil {
		t.Fatal(err)
	}
	t.Cleanup(func() { w.Close() })
	return w
}

func must(t *testing.T, err error) {
	t.Helper()
	if err != nil {
		t.Fatal(err)
	}
}

func colWidth(t *testing.T, path, col string) float64 {
	t.Helper()
	width, err := reopen(t, path).GetColWidth("Worksheet", col)
	must(t, err)
	return width
}

func wantWidth(t *testing.T, got, want float64, msg string) {
	t.Helper()
	if math.Abs(got-want) > 0.0005 {
		t.Errorf("%s: width = %v, want %v", msg, got, want)
	}
}

// --- auto-size --------------------------------------------------------------

// A random-access workbook used to measure at the call, so rows written
// afterwards never counted.
func TestAutoSizeMeasuresAtSave(t *testing.T) {
	w := newBook(t)
	path := filepath.Join(t.TempDir(), "a.xlsx")
	must(t, w.WriteRows("Worksheet", 1, 1, [][]compat.Cell{mustCells(t, "ab")}))
	if _, err := w.GetCell("Worksheet", "A1", GetRaw); err != nil { // leaves streaming
		t.Fatal(err)
	}
	must(t, w.SetColAutoSize("Worksheet", 1, 1))
	must(t, w.WriteRows("Worksheet", 2, 1, [][]compat.Cell{mustCells(t, "abcdef")}))
	must(t, w.SaveXlsx(path, ""))
	wantWidth(t, colWidth(t, path, "A"), 8.141, "row written after setAutoSize")
}

// Ten columns must cost one scan of the sheet, not ten.
func TestAutoSizeCostDoesNotGrowPerColumn(t *testing.T) {
	const rows, cols = 3000, 20
	run := func(sized int) time.Duration {
		w := newBook(t)
		data := make([][]compat.Cell, rows)
		for r := range data {
			vals := make([]any, cols)
			for c := range vals {
				vals[c] = fmt.Sprintf("value %d-%d", r, c)
			}
			data[r] = mustCells(t, vals...)
		}
		must(t, w.WriteRows("Worksheet", 1, 1, data))
		if _, err := w.GetCell("Worksheet", "A1", GetRaw); err != nil {
			t.Fatal(err)
		}
		start := time.Now()
		for c := 1; c <= sized; c++ {
			must(t, w.SetColAutoSize("Worksheet", c, c))
		}
		must(t, w.SaveXlsx(filepath.Join(t.TempDir(), "a.xlsx"), ""))
		return time.Since(start)
	}
	one, all := run(1), run(cols)
	if all > 4*one {
		t.Errorf("auto-sizing %d columns took %v, one column %v", cols, all, one)
	}
}

func TestAutoSizeUsesTheCellFont(t *testing.T) {
	w := newBook(t)
	path := filepath.Join(t.TempDir(), "a.xlsx")
	must(t, w.WriteRows("Worksheet", 1, 1, [][]compat.Cell{mustCells(t, "abcdef", "abcdef")}))
	must(t, w.ApplyStyle("Worksheet", "B1", `{"font":{"name":"Arial","size":20},"alignment":{"horizontal":"center"}}`))
	must(t, w.SetColAutoSize("Worksheet", 1, 2))
	must(t, w.SaveXlsx(path, ""))
	wantWidth(t, colWidth(t, path, "A"), 8.141, "default font")
	// Arial 20: 6*8*2 = 96 px, plus 3 "n" (48 px) because it is centred
	wantWidth(t, colWidth(t, path, "B"), 20.566, "Arial 20, centred")
}

// Widths measured with PhpSpreadsheet 5 on the same cells.
func TestAutoSizeMatchesPhpSpreadsheet(t *testing.T) {
	w := newBook(t)
	path := filepath.Join(t.TempDir(), "a.xlsx")
	must(t, w.WriteRows("Worksheet", 1, 1, [][]compat.Cell{mustCells(t, "ab\nabcdefgh", "abcdef", "আমার সোনার")}))
	must(t, w.ApplyStyle("Worksheet", "B1", `{"alignment":{"textRotation":45,"indent":2}}`))
	must(t, w.SetColAutoSize("Worksheet", 1, 3))
	must(t, w.SaveXlsx(path, ""))
	wantWidth(t, colWidth(t, path, "A"), 10.569, "line breaks")
	wantWidth(t, colWidth(t, path, "B"), 10.997, "rotated, indented")
	wantWidth(t, colWidth(t, path, "C"), 12.854, "Bangla")
}

func TestAutoSizeCountsTheTopOfAVerticalMerge(t *testing.T) {
	w := newBook(t)
	path := filepath.Join(t.TempDir(), "a.xlsx")
	must(t, w.WriteRows("Worksheet", 1, 1, [][]compat.Cell{
		mustCells(t, "abcdef"), mustCells(t, "a much longer hidden value"), mustCells(t, "abc"),
	}))
	must(t, w.MergeCells("Worksheet", "A1:A2"))
	must(t, w.SetColAutoSize("Worksheet", 1, 1))
	must(t, w.SaveXlsx(path, ""))
	wantWidth(t, colWidth(t, path, "A"), 8.141, "vertical merge")
}

func TestExplicitWidthAndClearCancelAutoSize(t *testing.T) {
	w := newBook(t)
	path := filepath.Join(t.TempDir(), "a.xlsx")
	must(t, w.WriteRows("Worksheet", 1, 1, [][]compat.Cell{mustCells(t, "abcdef", "abcdef")}))
	must(t, w.SetColAutoSize("Worksheet", 1, 2))
	must(t, w.SetColWidth("Worksheet", 1, 1, 30))
	must(t, w.ClearColAutoSize("Worksheet", 2, 2))
	must(t, w.SaveXlsx(path, ""))
	wantWidth(t, colWidth(t, path, "A"), 30, "explicit width wins")
	if got := colWidth(t, path, "B"); math.Abs(got-8.141) < 0.0005 {
		t.Errorf("cleared column was still auto-sized: %v", got)
	}
}

func TestAutoSizeFollowsInsertedAndRemovedColumns(t *testing.T) {
	w := newBook(t)
	path := filepath.Join(t.TempDir(), "a.xlsx")
	must(t, w.WriteRows("Worksheet", 1, 1, [][]compat.Cell{mustCells(t, "x", "y", "abcdef")}))
	must(t, w.SetColAutoSize("Worksheet", 3, 3))
	must(t, w.InsertCols("Worksheet", 1, 2)) // C → E
	must(t, w.RemoveCols("Worksheet", 1, 1)) // E → D
	must(t, w.SaveXlsx(path, ""))
	wantWidth(t, colWidth(t, path, "D"), 8.141, "shifted column")
}

func TestAutoSizeWorksAfterAStreamedSave(t *testing.T) {
	w := newBook(t)
	path := filepath.Join(t.TempDir(), "a.xlsx")
	must(t, w.WriteRows("Worksheet", 1, 1, [][]compat.Cell{mustCells(t, "abcdef")}))
	must(t, w.SaveXlsx(path, ""))
	must(t, w.SetColAutoSize("Worksheet", 1, 1))
	must(t, w.SaveXlsx(path, ""))
	wantWidth(t, colWidth(t, path, "A"), 8.141, "second save")
}

// --- comments ---------------------------------------------------------------

func commentsOf(t *testing.T, w *Workbook) map[string]string {
	t.Helper()
	raw, err := w.CommentsJSON("Worksheet")
	must(t, err)
	var list []struct{ Cell, Author, Text string }
	must(t, json.Unmarshal([]byte(raw), &list))
	out := map[string]string{}
	for _, c := range list {
		out[c.Cell] = c.Author + ":" + c.Text
	}
	return out
}

func TestCommentsAreReadableAndRemovable(t *testing.T) {
	w := newBook(t)
	must(t, w.SetComment("Worksheet", "B2", "QA", "old"))
	must(t, w.SetComment("Worksheet", "B2", "QA", "first"))
	must(t, w.SetComment("Worksheet", "C3", "QA", "second"))
	check := func(when string, want map[string]string) {
		t.Helper()
		if got := commentsOf(t, w); fmt.Sprint(got) != fmt.Sprint(want) {
			t.Errorf("%s: %v, want %v", when, got, want)
		}
	}
	check("queued", map[string]string{"B2": "QA:first", "C3": "QA:second"})
	must(t, w.RemoveComment("Worksheet", "C3"))
	check("removed while queued", map[string]string{"B2": "QA:first"})
	if _, err := w.GetCell("Worksheet", "A1", GetRaw); err != nil {
		t.Fatal(err)
	}
	check("applied", map[string]string{"B2": "QA:first"})
	must(t, w.RemoveComment("Worksheet", "B2"))
	check("removed after applying", map[string]string{})
}

func TestCommentsFollowStructureEdits(t *testing.T) {
	path := filepath.Join(t.TempDir(), "a.xlsx")
	w := newBook(t)
	must(t, w.WriteRows("Worksheet", 1, 1, [][]compat.Cell{mustCells(t, "x")}))
	must(t, w.SetComment("Worksheet", "A1", "QA", "stays"))
	must(t, w.SetComment("Worksheet", "B5", "QA", "moves"))
	must(t, w.SetComment("Worksheet", "B6", "QA", "moves too"))
	must(t, w.SetComment("Worksheet", "D9", "QA", "goes"))
	must(t, w.SaveXlsx(path, ""))

	o, err := Open(path, "", testEnv())
	must(t, err)
	defer o.Close()
	must(t, o.InsertRows("Worksheet", 3, 1))
	must(t, o.InsertCols("Worksheet", 2, 1))
	must(t, o.RemoveRows("Worksheet", 10, 1))
	want := map[string]string{"A1": "QA:stays", "C6": "QA:moves", "C7": "QA:moves too"}
	if got := commentsOf(t, o); fmt.Sprint(got) != fmt.Sprint(want) {
		t.Errorf("comments = %v, want %v", got, want)
	}
	must(t, o.SaveXlsx(path, ""))
	list, err := reopen(t, path).GetComments("Worksheet")
	must(t, err)
	if len(list) != 3 {
		t.Errorf("saved comments = %+v", list)
	}
}

// --- images -----------------------------------------------------------------

func pngBytes(t *testing.T, wd, ht int) []byte {
	t.Helper()
	var buf bytes.Buffer
	must(t, png.Encode(&buf, image.NewRGBA(image.Rect(0, 0, wd, ht))))
	return buf.Bytes()
}

func TestLoadedImagesAreReadableAndRemovable(t *testing.T) {
	dir := t.TempDir()
	src, path := filepath.Join(dir, "logo.png"), filepath.Join(dir, "a.xlsx")
	raw := pngBytes(t, 40, 20)
	must(t, os.WriteFile(src, raw, 0o600))
	w := newBook(t)
	must(t, w.AddImage("Worksheet", "B2", fmt.Sprintf(
		`{"path":%q,"name":"Logo","description":"{\"type\":\"logo\"}","width":80,"height":40,"offsetX":3,"offsetY":4}`, src)))
	must(t, w.SaveXlsx(path, ""))

	o, err := Open(path, "", testEnv())
	must(t, err)
	defer o.Close()
	read := func() []loadedImage {
		t.Helper()
		js, err := o.ImagesJSON("Worksheet")
		must(t, err)
		var list []loadedImage
		must(t, json.Unmarshal([]byte(js), &list))
		return list
	}
	list := read()
	if len(list) != 1 {
		t.Fatalf("images = %+v", list)
	}
	got := list[0]
	data, _ := base64.StdEncoding.DecodeString(got.Data)
	if !bytes.Equal(data, raw) {
		t.Error("image bytes differ")
	}
	got.Data = ""
	want := loadedImage{Cell: "B2", Name: "Logo", Description: `{"type":"logo"}`, Extension: ".png",
		Width: 80, Height: 40, OffsetX: 3, OffsetY: 4}
	if got != want {
		t.Errorf("image = %+v, want %+v", got, want)
	}
	must(t, o.RemoveImages("Worksheet", "B2"))
	if list := read(); len(list) != 0 {
		t.Errorf("image still there: %+v", list)
	}
}

func TestCellExists(t *testing.T) {
	w := newBook(t)
	must(t, w.WriteRows("Worksheet", 1, 1, [][]compat.Cell{mustCells(t, nil, "x")}))
	must(t, w.ApplyStyle("Worksheet", "D1", `{"font":{"bold":true}}`))
	for cell, want := range map[string]bool{"A1": false, "B1": true, "C1": false, "D1": true, "Z99": false} {
		got, err := w.CellExists("Worksheet", cell)
		must(t, err)
		if got != want {
			t.Errorf("CellExists(%s) = %v", cell, got)
		}
	}
}

// Every cell must end up with all styles that cover it, in call order, however
// many style calls a report makes and however large the ranges are.
func TestStylesLayerPerCellAtAnyScale(t *testing.T) {
	type call struct {
		c1, r1, c2, r2 int
		key            string
		val            any
	}
	check := func(t *testing.T, rows, cols int, calls []call, late int) {
		t.Helper()
		w := newBook(t)
		data := make([][]compat.Cell, rows)
		for i := range data {
			row := make([]any, cols)
			for j := range row {
				row[j] = "x"
			}
			data[i] = mustCells(t, row...)
		}
		must(t, w.WriteRows("Worksheet", 1, 1, data))
		for i, c := range calls {
			if i == late { // the rest is styled in random-access mode
				_, err := w.CellExists("Worksheet", "A1")
				must(t, err)
			}
			tl, _ := excelize.CoordinatesToCellName(c.c1, c.r1)
			br, _ := excelize.CoordinatesToCellName(c.c2, c.r2)
			spec, _ := json.Marshal(map[string]any{"font": map[string]any{c.key: c.val}})
			must(t, w.ApplyStyle("Worksheet", tl+":"+br, string(spec)))
		}
		_, err := w.CellExists("Worksheet", "A1")
		must(t, err)
		bad := 0
		step := max(1, rows/500)
		for r := 1; r <= rows; r++ {
			if r > 5 && r < rows-5 && r%step != 0 {
				continue
			}
			for c := 1; c <= cols; c++ {
				size, bold, italic := 11.0, false, false
				for _, k := range calls {
					if r < k.r1 || r > k.r2 || c < k.c1 || c > k.c2 {
						continue
					}
					switch k.key {
					case "size":
						size = float64(k.val.(int))
					case "bold":
						bold = k.val.(bool)
					case "italic":
						italic = k.val.(bool)
					}
				}
				name, _ := excelize.CoordinatesToCellName(c, r)
				id, err := w.f.GetCellStyle("Worksheet", name)
				must(t, err)
				st, err := w.f.GetStyle(id)
				must(t, err)
				got := excelize.Font{Size: 11}
				if st.Font != nil {
					got = *st.Font
				}
				if got.Size == 0 {
					got.Size = 11 // not set: the workbook default
				}
				if got.Size != size || got.Bold != bold || got.Italic != italic {
					if bad++; bad < 4 {
						t.Errorf("%s: size %v bold %v italic %v, want %v %v %v", name, got.Size, got.Bold, got.Italic, size, bold, italic)
					}
				}
			}
		}
		if bad > 0 {
			t.Errorf("%d cells wrong", bad)
		}
	}

	t.Run("many calls", func(t *testing.T) {
		rng := rand.New(rand.NewSource(1))
		for _, late := range []int{-1, 0, 60} {
			var calls []call
			for i := 0; i < 120; i++ {
				r1, c1 := 1+rng.Intn(20), 1+rng.Intn(8)
				c := call{c1: c1, r1: r1, c2: c1 + rng.Intn(9-c1), r2: r1 + rng.Intn(21-r1)}
				switch rng.Intn(3) {
				case 0:
					c.key, c.val = "size", 8+rng.Intn(12)
				case 1:
					c.key, c.val = "bold", rng.Intn(2) == 0
				default:
					c.key, c.val = "italic", rng.Intn(2) == 0
				}
				calls = append(calls, c)
			}
			check(t, 20, 8, calls, late)
		}
	})
	t.Run("large ranges", func(t *testing.T) {
		check(t, 20000, 6, []call{
			{1, 2, 1, 20000, "italic", true},
			{1, 1, 6, 2, "size", 12},
			{1, 2, 6, 19999, "size", 10},
			{3, 1, 3, 20000, "bold", true},
		}, -1)
	})
}
