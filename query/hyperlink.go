package query

import (
	"fmt"

	"github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/datasource"
	toolkiterrors "github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/errors"
	cells "github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/internal/aspose/cells"
	engine "github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/internal/aspose/engine"
)

// Hyperlink is one hyperlink in toolkit-native values. It is a snapshot:
// reading it does not keep any engine object alive.
type Hyperlink struct {
	// Address is the link target — a URL, a mailto:, or an internal reference.
	Address string
	// TextToDisplay is the text shown in the anchored cells.
	TextToDisplay string
	// ScreenTip is the hover tooltip, empty when none is set.
	ScreenTip string
	// Row and Column are the zero-based top-left cell of the anchor area.
	Row    int
	Column int
	// RowCount and ColumnCount are the size of the anchor area, at least 1.
	RowCount    int
	ColumnCount int
}

// ReadCellHyperlink returns the hyperlink whose anchor area covers the cell
// identified by its Excel reference, e.g. "B2". When no hyperlink covers the
// cell, the error wraps ErrHyperlinkNotFound.
//
// Example:
//
//	link, err := query.ReadCellHyperlink(
//		datasource.FilePathSource("data.xlsx"), "B2")
func ReadCellHyperlink(source datasource.DataSource, ref string, opts ...Option) (Hyperlink, error) {
	engine.LockEngine()
	defer engine.UnlockEngine()
	cfg := defaultOptions()
	applyOptions(cfg, opts)
	if source == nil {
		return Hyperlink{}, toolkiterrors.ErrDataSourceNil
	}
	parsed, err := ParseCellRefWithinGrid(ref)
	if err != nil {
		return Hyperlink{}, err
	}
	workbook, err := cells.GetWorkbookWithDataSourceAndOptions(source, cfg.load)
	if err != nil {
		return Hyperlink{}, err
	}
	defer engine.CloseWorkbook(workbook)
	ws, err := sheetFor(cfg, workbook)
	if err != nil {
		return Hyperlink{}, err
	}
	snap, found, err := cells.FindHyperlink(ws, int32(parsed.Row), int32(parsed.Col))
	if err != nil {
		return Hyperlink{}, err
	}
	if !found {
		return Hyperlink{}, fmt.Errorf("cell %s carries no hyperlink: %w", ref, toolkiterrors.ErrHyperlinkNotFound)
	}
	return hyperlinkFromSnapshot(snap), nil
}

// ReadHyperlinks returns every hyperlink on the selected worksheet, in the
// engine's collection order. A sheet without hyperlinks yields an empty slice
// and a nil error.
//
// Example:
//
//	links, err := query.ReadHyperlinks(
//		datasource.FilePathSource("data.xlsx"), query.WithSheetIndex(0))
func ReadHyperlinks(source datasource.DataSource, opts ...Option) ([]Hyperlink, error) {
	engine.LockEngine()
	defer engine.UnlockEngine()
	cfg := defaultOptions()
	applyOptions(cfg, opts)
	if source == nil {
		return nil, toolkiterrors.ErrDataSourceNil
	}
	workbook, err := cells.GetWorkbookWithDataSourceAndOptions(source, cfg.load)
	if err != nil {
		return nil, err
	}
	defer engine.CloseWorkbook(workbook)
	ws, err := sheetFor(cfg, workbook)
	if err != nil {
		return nil, err
	}
	snaps, err := cells.ListHyperlinks(ws)
	if err != nil {
		return nil, err
	}
	out := make([]Hyperlink, 0, len(snaps))
	for _, snap := range snaps {
		out = append(out, hyperlinkFromSnapshot(snap))
	}
	return out, nil
}

func hyperlinkFromSnapshot(snap cells.HyperlinkSnapshot) Hyperlink {
	return Hyperlink{
		Address:       snap.Address,
		TextToDisplay: snap.TextToDisplay,
		ScreenTip:     snap.ScreenTip,
		Row:           snap.Row,
		Column:        snap.Column,
		RowCount:      snap.RowCount,
		ColumnCount:   snap.ColumnCount,
	}
}
