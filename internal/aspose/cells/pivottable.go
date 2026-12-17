package cells

import (
	"fmt"

	engine "github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/internal/aspose/engine"
	asposecells "github.com/aspose-cells/aspose-cells-go-cpp/v26"
)

// PivotTables returns the worksheet's pivot table collection. The handle is
// derived and disarmed so the binding's finalizer cannot free a
// worksheet-owned object from the GC goroutine.
func PivotTables(ws *asposecells.Worksheet) (*asposecells.PivotTableCollection, error) {
	pts, err := engine.Derive(ws.GetPivotTables())
	if err != nil {
		return nil, err
	}
	if pts == nil {
		return nil, fmt.Errorf("worksheet returned no pivot table collection")
	}
	null, err := pts.IsNull()
	if err != nil {
		return nil, err
	}
	if null {
		return nil, fmt.Errorf("worksheet returned no pivot table collection")
	}
	return pts, nil
}

// AddPivotTable creates a pivot table named tableName on ws, fed by
// sourceData (an A1-style area, sheet-qualified like "Data!A1:C10") and
// anchored at destCell ("E1"). The returned handle is disarmed and
// worksheet-owned; the caller places its fields and calls CalculateData.
func AddPivotTable(ws *asposecells.Worksheet, sourceData, destCell, tableName string) (*asposecells.PivotTable, error) {
	pts, err := PivotTables(ws)
	if err != nil {
		return nil, err
	}
	// The engine takes the table name through a create-options object (the
	// binding replaced the old Add overload with options since v26.12.0). The
	// options are caller-owned: freed deterministically under the engine lock
	// rather than left to the binding's finalizer.
	opts, err := asposecells.NewPivotTableCreateOptions()
	if err != nil {
		return nil, err
	}
	defer asposecells.DeletePivotTableCreateOptions(opts)
	if err := opts.SetTableName(tableName); err != nil {
		return nil, fmt.Errorf("pivot create options: table name %q: %w", tableName, err)
	}
	pt, err := engine.DerivePtr(pts.Add_String_String_PivotTableCreateOptions(sourceData, destCell, opts))
	if err != nil {
		return nil, fmt.Errorf("add pivot table %q from %q: %w", tableName, sourceData, err)
	}
	return pt, nil
}

// PivotFieldNames lists the names of every field in a pivot field collection
// getter such as PivotTable.GetRowFields. Each derived handle is disarmed;
// the collections and fields are pivot-table-owned and are never freed here.
func PivotFieldNames(get func() (*asposecells.PivotFieldCollection, error)) ([]string, error) {
	fc, err := engine.Derive(get())
	if err != nil {
		return nil, err
	}
	if fc == nil {
		return nil, nil
	}
	count, err := fc.GetCount()
	if err != nil {
		return nil, err
	}
	names := make([]string, 0, count)
	for i := int32(0); i < count; i++ {
		field, err := engine.DerivePtr(fc.Get_Int(i))
		if err != nil {
			return nil, err
		}
		name, err := field.GetName()
		if err != nil {
			return nil, err
		}
		names = append(names, name)
	}
	return names, nil
}

// PivotTableAnchor returns the zero-based top-left cell of a pivot table's
// outer range (GetTableRange1), or (-1, -1) when the table has no range yet.
func PivotTableAnchor(pt *asposecells.PivotTable) (row, column int, err error) {
	area, err := engine.Derive(pt.GetTableRange1())
	if err != nil {
		return 0, 0, err
	}
	if area == nil {
		return -1, -1, nil
	}
	startRow, err := area.Get_StartRow()
	if err != nil {
		return 0, 0, err
	}
	startCol, err := area.Get_StartColumn()
	if err != nil {
		return 0, 0, err
	}
	return int(startRow), int(startCol), nil
}
