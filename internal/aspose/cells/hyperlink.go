package cells

import (
	"fmt"

	toolkiterrors "github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/errors"
	engine "github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/internal/aspose/engine"
	asposecells "github.com/aspose-cells/aspose-cells-go-cpp/v26"
)

// Hyperlinks returns the worksheet's hyperlink collection. The handle is
// derived and disarmed so the binding's finalizer cannot free a
// worksheet-owned object from the GC goroutine. A nil or null handle becomes
// an error rather than an empty collection, so a caller can tell "this sheet
// has no hyperlinks" from "the handle is unusable".
func Hyperlinks(ws *asposecells.Worksheet) (*asposecells.HyperlinkCollection, error) {
	links, err := engine.Derive(ws.GetHyperlinks())
	if err != nil {
		return nil, err
	}
	if links == nil {
		return nil, fmt.Errorf("worksheet returned no hyperlink collection: %w", toolkiterrors.ErrHyperlinkNotFound)
	}
	null, err := links.IsNull()
	if err != nil {
		return nil, err
	}
	if null {
		return nil, fmt.Errorf("worksheet returned no hyperlink collection: %w", toolkiterrors.ErrHyperlinkNotFound)
	}
	return links, nil
}

// HyperlinkSnapshot holds one hyperlink in plain Go values, so it stays valid
// after the workbook is closed.
type HyperlinkSnapshot struct {
	Address       string
	TextToDisplay string
	ScreenTip     string
	// Row and Column are the zero-based top-left cell of the anchor area.
	Row    int
	Column int
	// RowCount and ColumnCount are the size of the anchor area, at least 1.
	RowCount    int
	ColumnCount int
}

// ReadHyperlinkSnapshot copies one binding hyperlink into plain values,
// including its anchor area. The link handle must already be disarmed; the
// snapshot does not retain it.
func ReadHyperlinkSnapshot(link *asposecells.Hyperlink) (HyperlinkSnapshot, error) {
	var snap HyperlinkSnapshot
	address, err := link.GetAddress()
	if err != nil {
		return snap, err
	}
	text, err := link.GetTextToDisplay()
	if err != nil {
		return snap, err
	}
	tip, err := link.GetScreenTip()
	if err != nil {
		return snap, err
	}
	area, err := engine.Derive(link.GetArea())
	if err != nil {
		return snap, err
	}
	startRow, err := area.Get_StartRow()
	if err != nil {
		return snap, err
	}
	endRow, err := area.Get_EndRow()
	if err != nil {
		return snap, err
	}
	startCol, err := area.Get_StartColumn()
	if err != nil {
		return snap, err
	}
	endCol, err := area.Get_EndColumn()
	if err != nil {
		return snap, err
	}
	return HyperlinkSnapshot{
		Address:       address,
		TextToDisplay: text,
		ScreenTip:     tip,
		Row:           int(startRow),
		Column:        int(startCol),
		RowCount:      int(endRow - startRow + 1),
		ColumnCount:   int(endCol - startCol + 1),
	}, nil
}

// FindHyperlink returns the snapshot of the hyperlink whose anchor area covers
// (row, column), and reports whether there is one. The engine offers no lookup
// by cell, so the collection is walked — hyperlink counts are small in
// practice, and every handle on the way is disarmed.
func FindHyperlink(ws *asposecells.Worksheet, row, column int32) (HyperlinkSnapshot, bool, error) {
	links, err := Hyperlinks(ws)
	if err != nil {
		return HyperlinkSnapshot{}, false, err
	}
	count, err := links.GetCount()
	if err != nil {
		return HyperlinkSnapshot{}, false, err
	}
	for i := int32(0); i < count; i++ {
		link, err := engine.DerivePtr(links.Get(i))
		if err != nil {
			return HyperlinkSnapshot{}, false, err
		}
		snap, err := ReadHyperlinkSnapshot(link)
		if err != nil {
			return HyperlinkSnapshot{}, false, err
		}
		if row >= int32(snap.Row) && row < int32(snap.Row+snap.RowCount) &&
			column >= int32(snap.Column) && column < int32(snap.Column+snap.ColumnCount) {
			return snap, true, nil
		}
	}
	return HyperlinkSnapshot{}, false, nil
}

// ListHyperlinks returns every hyperlink on the worksheet, in collection
// order.
func ListHyperlinks(ws *asposecells.Worksheet) ([]HyperlinkSnapshot, error) {
	links, err := Hyperlinks(ws)
	if err != nil {
		return nil, err
	}
	count, err := links.GetCount()
	if err != nil {
		return nil, err
	}
	out := make([]HyperlinkSnapshot, 0, count)
	for i := int32(0); i < count; i++ {
		link, err := engine.DerivePtr(links.Get(i))
		if err != nil {
			return nil, err
		}
		snap, err := ReadHyperlinkSnapshot(link)
		if err != nil {
			return nil, err
		}
		out = append(out, snap)
	}
	return out, nil
}

// AddHyperlinkAt adds a hyperlink to address anchored at the zero-based cell
// (row, column) and covering rowCount x columnCount cells (each at least 1).
// Empty textToDisplay or screenTip leaves the engine default (the address as
// display text, no tip).
func AddHyperlinkAt(ws *asposecells.Worksheet, row, column, rowCount, columnCount int, address, textToDisplay, screenTip string) error {
	if address == "" {
		return fmt.Errorf("hyperlink address is empty: %w", toolkiterrors.ErrInvalidValue)
	}
	if rowCount < 1 || columnCount < 1 {
		return fmt.Errorf("hyperlink span %dx%d: %w", rowCount, columnCount, toolkiterrors.ErrInvalidCount)
	}
	if row < 0 || column < 0 || row >= MaxGridRows || column >= MaxGridCols ||
		row+rowCount-1 >= MaxGridRows || column+columnCount-1 >= MaxGridCols {
		return fmt.Errorf("hyperlink area (%d,%d)-(%d,%d) lies outside the %d row x %d column worksheet grid: %w",
			row, column, row+rowCount-1, column+columnCount-1, MaxGridRows, MaxGridCols, toolkiterrors.ErrInvalidRange)
	}
	links, err := Hyperlinks(ws)
	if err != nil {
		return err
	}
	index, err := links.Add_Int_Int_Int_Int_String(int32(row), int32(column), int32(rowCount), int32(columnCount), address)
	if err != nil {
		return fmt.Errorf("add hyperlink at (%d,%d): %w", row, column, err)
	}
	if index < 0 {
		return fmt.Errorf("add hyperlink at (%d,%d) returned no index: %w", row, column, toolkiterrors.ErrHyperlinkNotFound)
	}
	if textToDisplay == "" && screenTip == "" {
		return nil
	}
	// The added link is re-opened by index to set its optional text; the
	// handle is worksheet-owned, so it is disarmed rather than freed.
	link, err := engine.DerivePtr(links.Get(index))
	if err != nil {
		return fmt.Errorf("re-open added hyperlink: %w", err)
	}
	if textToDisplay != "" {
		if err := link.SetTextToDisplay(textToDisplay); err != nil {
			return fmt.Errorf("set hyperlink display text: %w", err)
		}
	}
	if screenTip != "" {
		if err := link.SetScreenTip(screenTip); err != nil {
			return fmt.Errorf("set hyperlink screen tip: %w", err)
		}
	}
	return nil
}
