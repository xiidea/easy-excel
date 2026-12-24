package core

import (
	"bytes"
	"encoding/base64"
	"encoding/json"
	"errors"
	"image"
	"math"

	"github.com/xuri/excelize/v2"
)

// loadedImage describes one picture already placed on a sheet.
type loadedImage struct {
	Cell        string `json:"cell"`
	Name        string `json:"name"`
	Description string `json:"description"`
	Extension   string `json:"extension"`
	Data        string `json:"data"` // base64
	Width       int    `json:"width"`
	Height      int    `json:"height"`
	OffsetX     int    `json:"offsetX"`
	OffsetY     int    `json:"offsetY"`
}

// ImagesJSON lists the pictures a loaded workbook carries on a sheet. A sheet
// still being streamed has none, and is not degraded to find out.
func (w *Workbook) ImagesJSON(sheet string) (string, error) {
	w.mu.Lock()
	defer w.mu.Unlock()
	if w.closed {
		return "", errClosed
	}
	st, err := w.state(sheet)
	if err != nil {
		return "", err
	}
	out := []loadedImage{}
	if st.random() {
		cells, err := w.f.GetPictureCells(sheet)
		for _, cell := range distinct(cells) {
			pics, picErr := w.f.GetPictures(sheet, cell)
			err = errors.Join(err, picErr)
			for _, p := range pics {
				out = append(out, describePicture(cell, p))
			}
		}
		if err != nil {
			return "", err
		}
	}
	encoded, err := json.Marshal(out)
	return string(encoded), err
}

// distinct drops repeats, keeping first-seen order: excelize lists a cell twice
// when it holds both an in-cell and a floating picture.
func distinct(cells []string) []string {
	out := make([]string, 0, len(cells))
	seen := make(map[string]bool, len(cells))
	for _, cell := range cells {
		if !seen[cell] {
			seen[cell] = true
			out = append(out, cell)
		}
	}
	return out
}

func describePicture(cell string, p excelize.Picture) loadedImage {
	img := loadedImage{Cell: cell, Extension: p.Extension, Data: base64.StdEncoding.EncodeToString(p.File)}
	cfg, _, err := image.DecodeConfig(bytes.NewReader(p.File))
	if f := p.Format; f != nil {
		img.Name, img.Description = f.Name, f.AltText
		img.OffsetX, img.OffsetY = f.OffsetX, f.OffsetY
		if err == nil {
			img.Width = int(math.Round(float64(cfg.Width) * f.ScaleX))
			img.Height = int(math.Round(float64(cfg.Height) * f.ScaleY))
		}
	}
	return img
}

// RemoveImages deletes every picture anchored at a cell.
func (w *Workbook) RemoveImages(sheet, cell string) error {
	w.mu.Lock()
	defer w.mu.Unlock()
	if w.closed {
		return errClosed
	}
	st, err := w.state(sheet)
	if err != nil {
		return err
	}
	if err := w.ensureRandom(sheet, st); err != nil {
		return err
	}
	return w.f.DeletePicture(sheet, cell)
}
