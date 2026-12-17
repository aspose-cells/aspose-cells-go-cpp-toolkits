package query

import (
	"github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/datasource"
	toolkiterrors "github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/errors"
	cells "github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/internal/aspose/cells"
	engine "github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/internal/aspose/engine"
)

// ShapeInfo is one drawing object — picture, chart, text box, auto shape,
// control — in toolkit-native values. It is a snapshot: reading it does not
// keep any engine object alive.
type ShapeInfo struct {
	// Name is the shape's name in the document.
	Name string
	// Type is the stable name of the engine's drawing type: "TextBox",
	// "Picture", "Chart", "Rectangle", "Oval", "CheckBox", and so on. An
	// unknown member renders as "MsoDrawingType(<n>)" rather than failing the
	// read.
	Type string
	// Text is the shape's text content; empty for shapes without text.
	Text string
	// AlternativeText is the shape's alt text, empty when unset.
	AlternativeText string
	// Anchor cells, zero-based and inclusive. A shape floating free of the
	// grid may report -1 edges.
	UpperLeftRow     int
	UpperLeftColumn  int
	LowerRightRow    int
	LowerRightColumn int
}

// ReadShapes returns every shape on the selected worksheet, in the engine's
// collection order. A sheet without shapes yields an empty slice and a nil
// error.
//
// Example:
//
//	shapes, err := query.ReadShapes(
//		datasource.FilePathSource("report.xlsx"), query.WithSheetIndex(0))
//	for _, s := range shapes {
//		fmt.Println(s.Type, s.Name, s.Text)
//	}
func ReadShapes(source datasource.DataSource, opts ...Option) ([]ShapeInfo, error) {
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
	snaps, err := cells.ListShapes(ws)
	if err != nil {
		return nil, err
	}
	out := make([]ShapeInfo, 0, len(snaps))
	for _, snap := range snaps {
		out = append(out, ShapeInfo{
			Name:             snap.Name,
			Type:             snap.Type,
			Text:             snap.Text,
			AlternativeText:  snap.AlternativeText,
			UpperLeftRow:     snap.UpperLeftRow,
			UpperLeftColumn:  snap.UpperLeftColumn,
			LowerRightRow:    snap.LowerRightRow,
			LowerRightColumn: snap.LowerRightColumn,
		})
	}
	return out, nil
}
