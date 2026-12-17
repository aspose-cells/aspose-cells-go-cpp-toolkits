package query

import (
	"github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/datasource"
	toolkiterrors "github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/errors"
	cells "github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/internal/aspose/cells"
	engine "github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/internal/aspose/engine"
	asposecells "github.com/aspose-cells/aspose-cells-go-cpp/v26"
)

// PivotTableInfo is one pivot table in toolkit-native values. It is a
// snapshot: reading it does not keep any engine object alive.
type PivotTableInfo struct {
	// Name is the pivot table's name, e.g. "SalesPivot".
	Name string
	// Row and Column are the zero-based top-left cell of the table's outer
	// range, or -1 when the table has no range yet.
	Row    int
	Column int
	// RowFields, ColumnFields, PageFields, and DataFields list the source
	// field names placed in each pivot area, in placement order.
	RowFields    []string
	ColumnFields []string
	PageFields   []string
	DataFields   []string
}

// ReadPivotTables returns every pivot table on the selected worksheet, in the
// engine's collection order. A sheet without pivot tables yields an empty
// slice and a nil error.
//
// Example:
//
//	tables, err := query.ReadPivotTables(
//		datasource.FilePathSource("report.xlsx"), query.WithSheetIndex(0))
func ReadPivotTables(source datasource.DataSource, opts ...Option) ([]PivotTableInfo, error) {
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
	pts, err := cells.PivotTables(ws)
	if err != nil {
		return nil, err
	}
	count, err := pts.GetCount()
	if err != nil {
		return nil, err
	}
	out := make([]PivotTableInfo, 0, count)
	for i := int32(0); i < count; i++ {
		pt, err := engine.DerivePtr(pts.Get_Int(i))
		if err != nil {
			return nil, err
		}
		info, err := readPivotTable(pt)
		if err != nil {
			return nil, err
		}
		out = append(out, info)
	}
	return out, nil
}

func readPivotTable(pt *asposecells.PivotTable) (PivotTableInfo, error) {
	var info PivotTableInfo
	name, err := pt.GetName()
	if err != nil {
		return info, err
	}
	info.Name = name
	info.Row, info.Column, err = cells.PivotTableAnchor(pt)
	if err != nil {
		return info, err
	}
	if info.RowFields, err = cells.PivotFieldNames(pt.GetRowFields); err != nil {
		return info, err
	}
	if info.ColumnFields, err = cells.PivotFieldNames(pt.GetColumnFields); err != nil {
		return info, err
	}
	if info.PageFields, err = cells.PivotFieldNames(pt.GetPageFields); err != nil {
		return info, err
	}
	if info.DataFields, err = cells.PivotFieldNames(pt.GetDataFields); err != nil {
		return info, err
	}
	return info, nil
}
