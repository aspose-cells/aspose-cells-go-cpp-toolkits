package editor

import (
	"fmt"
	"strings"

	toolkiterrors "github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/errors"
	cells "github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/internal/aspose/cells"
	engine "github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/internal/aspose/engine"
	"github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/internal/aspose/enums"
	asposecells "github.com/aspose-cells/aspose-cells-go-cpp/v26"
)

// PivotOption configures AddPivotTable.
type PivotOption func(*pivotConfig)

type pivotConfig struct {
	rows    []string
	columns []string
	page    []string
	data    []pivotDataField
}

type pivotDataField struct {
	name     string
	function string
}

// WithPivotRowFields places source fields, by name, into the pivot's row
// area, in the order given.
func WithPivotRowFields(names ...string) PivotOption {
	return func(c *pivotConfig) { c.rows = append(c.rows, names...) }
}

// WithPivotColumnFields places source fields, by name, into the pivot's
// column area, in the order given.
func WithPivotColumnFields(names ...string) PivotOption {
	return func(c *pivotConfig) { c.columns = append(c.columns, names...) }
}

// WithPivotPageFields places source fields, by name, into the pivot's page
// (report filter) area, in the order given.
func WithPivotPageFields(names ...string) PivotOption {
	return func(c *pivotConfig) { c.page = append(c.page, names...) }
}

// WithPivotDataField places a source field into the data (values) area.
// function is a consolidation-function name — "sum", "count", "average",
// "max", "min", "product", "countnums", "stddev", "stddevp", "var", "varp",
// "distinctcount" — matched case- and punctuation-insensitively; the empty
// string leaves the engine default. An unknown name is ErrInvalidEnumValue.
func WithPivotDataField(name, function string) PivotOption {
	return func(c *pivotConfig) { c.data = append(c.data, pivotDataField{name: name, function: function}) }
}

// AddPivotTable creates a WorksheetAction that builds a pivot table named
// tableName on the target worksheet, anchored at destCell (an Excel reference
// such as "E1"), and fed by sourceData — an A1-style area that may be
// sheet-qualified ("Data!A1:C10"). An unqualified area is resolved against
// the worksheet the action runs on; note that in evaluation mode a
// worksheet's name can be corrupted at load time, so prefer the qualified
// form there.
//
// Fields are placed from the WithPivot* options and the table is calculated
// before the action returns. An empty table name or field name is
// ErrInvalidValue; an area or destination off the grid is ErrInvalidCellRef /
// ErrInvalidRange.
//
// Example:
//
//	editor.InWorksheet(0, editor.AddPivotTable("A1:C10", "E1", "SalesPivot",
//		editor.WithPivotRowFields("Region"),
//		editor.WithPivotDataField("Amount", "sum")))
func AddPivotTable(sourceData, destCell, tableName string, opts ...PivotOption) WorksheetAction {
	cfg := &pivotConfig{}
	for _, opt := range opts {
		if opt != nil {
			opt(cfg)
		}
	}
	return func(worksheet *asposecells.Worksheet) error {
		if tableName == "" {
			return fmt.Errorf("pivot table name is empty: %w", toolkiterrors.ErrInvalidValue)
		}
		if _, err := cells.ParseCellRefWithinGrid(destCell); err != nil {
			return err
		}
		area := sourceData
		if i := strings.LastIndex(sourceData, "!"); i >= 0 {
			area = sourceData[i+1:]
		}
		if _, err := cells.ParseAreaWithinGrid(area); err != nil {
			return err
		}
		if !strings.Contains(sourceData, "!") {
			// Qualify the source with this sheet's name so the engine cannot
			// resolve it against some other active sheet.
			name, err := worksheet.GetName()
			if err != nil {
				return err
			}
			sourceData = name + "!" + area
		}
		for _, group := range [][]string{cfg.rows, cfg.columns, cfg.page} {
			for _, name := range group {
				if name == "" {
					return fmt.Errorf("pivot field name is empty: %w", toolkiterrors.ErrInvalidValue)
				}
			}
		}
		// Resolve every consolidation function before touching the engine, so
		// a typo fails before a half-built pivot table is left behind.
		dataFunctions := make([]asposecells.ConsolidationFunction, len(cfg.data))
		for i, d := range cfg.data {
			if d.name == "" {
				return fmt.Errorf("pivot data field name is empty: %w", toolkiterrors.ErrInvalidValue)
			}
			if d.function == "" {
				continue
			}
			fn, err := enums.ConsolidationFunction(d.function)
			if err != nil {
				return err
			}
			dataFunctions[i] = fn
		}
		pt, err := cells.AddPivotTable(worksheet, sourceData, destCell, tableName)
		if err != nil {
			return err
		}
		for _, name := range cfg.rows {
			if err := addPivotField(pt, asposecells.PivotFieldType_Row, name); err != nil {
				return err
			}
		}
		for _, name := range cfg.columns {
			if err := addPivotField(pt, asposecells.PivotFieldType_Column, name); err != nil {
				return err
			}
		}
		for _, name := range cfg.page {
			if err := addPivotField(pt, asposecells.PivotFieldType_Page, name); err != nil {
				return err
			}
		}
		for i, d := range cfg.data {
			if err := addPivotField(pt, asposecells.PivotFieldType_Data, d.name); err != nil {
				return err
			}
			if d.function == "" {
				continue
			}
			fields, err := engine.Derive(pt.GetDataFields())
			if err != nil {
				return err
			}
			field, err := engine.DerivePtr(fields.Get_Int(int32(i)))
			if err != nil {
				return fmt.Errorf("re-open pivot data field %q: %w", d.name, err)
			}
			if err := field.SetFunction(dataFunctions[i]); err != nil {
				return fmt.Errorf("set pivot data field %q function: %w", d.name, err)
			}
		}
		if err := pt.CalculateData(); err != nil {
			return fmt.Errorf("calculate pivot table %q: %w", tableName, err)
		}
		return nil
	}
}

// addPivotField places one source field, by name, into a pivot area.
func addPivotField(pt *asposecells.PivotTable, area asposecells.PivotFieldType, name string) error {
	if _, err := pt.AddFieldToArea_PivotFieldType_String(area, name); err != nil {
		return fmt.Errorf("add pivot field %q: %w", name, err)
	}
	return nil
}
