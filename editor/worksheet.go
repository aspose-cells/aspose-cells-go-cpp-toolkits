package editor

import (
	"fmt"
	"math"
	"strings"
	"time"

	toolkiterrors "github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/errors"
	cells "github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/internal/aspose/cells"
	engine "github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/internal/aspose/engine"
	asposecells "github.com/aspose-cells/aspose-cells-go-cpp/v26"
)

// checkCell rejects a coordinate outside the worksheet grid. The engine
// accepts an out-of-grid coordinate and then either indexes out of bounds or
// silently matches nothing; narrowing an int to int32 first can also wrap a
// large index negative. The check belongs at the API boundary.
func checkCell(row, column int) error {
	if row < 0 || row >= cells.MaxGridRows || column < 0 || column >= cells.MaxGridCols {
		return fmt.Errorf("cell (%d,%d) lies outside the %d row x %d column worksheet grid: %w",
			row, column, cells.MaxGridRows, cells.MaxGridCols, toolkiterrors.ErrInvalidRange)
	}
	return nil
}

// checkSpan rejects a rectangle that is empty, starts off-grid, or runs past
// the grid's last row or column.
func checkSpan(beginRow, beginColumn, rows, columns int) error {
	if rows <= 0 || columns <= 0 {
		return fmt.Errorf("range at (%d,%d) is %d rows x %d columns: %w",
			beginRow, beginColumn, rows, columns, toolkiterrors.ErrInvalidCount)
	}
	if beginRow < 0 || beginColumn < 0 ||
		int64(beginRow)+int64(rows) > cells.MaxGridRows ||
		int64(beginColumn)+int64(columns) > cells.MaxGridCols {
		return fmt.Errorf("range %d rows x %d columns at (%d,%d) lies outside the %d row x %d column worksheet grid: %w",
			rows, columns, beginRow, beginColumn, cells.MaxGridRows, cells.MaxGridCols, toolkiterrors.ErrInvalidRange)
	}
	return nil
}

// SetCellValue creates a WorksheetAction that sets the value of a specific cell.
// It uses a type switch to handle various data types and converts them into
// Aspose.Cells compatible objects before writing.
//
// Parameters:
//   - row: The zero-based row index of the target cell.
//   - column: The zero-based column index of the target cell.
//   - value: The value to set. Supported types include int8, uint16, uint64, int16,
//     int32, int, int64, float32, float64, string, bool, and time.Time.
//
// Returns:
//   - WorksheetAction: A function that modifies the specified cell. Returns an error
//     if the provided value type is unsupported.
func SetCellValue(row, column int, value interface{}) WorksheetAction {
	return func(worksheet *asposecells.Worksheet) error {
		if err := checkCell(row, column); err != nil {
			return err
		}
		cells, err := engine.DerivePtr(worksheet.GetCells())
		if err != nil {
			return err
		}
		cell, err := engine.DerivePtr(cells.Get_Int_Int(int32(row), int32(column)))
		if err != nil {
			return err
		}
		if err := putValue(cell, value); err != nil {
			return err
		}
		if t, ok := value.(time.Time); ok {
			return applyDateValueFormat(cell, t)
		}
		return nil
	}
}

// putValue writes value to the cell.
//
// The common scalar types go through the engine's typed PutValue calls: one
// cgo call and no native allocation per cell, where the Object path costs an
// extra allocation, an extra call, and a release. Integers too wide for
// PutValue_Int fall through to the Object path, which boxes them without
// narrowing. The box is freed deterministically under the engine lock instead
// of being left to the binding's finalizer: the finalizer enters the engine
// from the GC goroutine without the lock, and at WriteRows scale a box per
// cell accumulates native memory faster than the GC — which sees only the
// tiny Go wrapper — reclaims it.
func putValue(cell *asposecells.Cell, value interface{}) error {
	switch v := value.(type) {
	case string:
		return cell.PutValue_String(v)
	case bool:
		return cell.PutValue_Bool(v)
	case float64:
		return cell.PutValue_Double(v)
	case float32:
		return cell.PutValue_Double(float64(v))
	case time.Time:
		// PutValue_Date truncates to seconds, exactly like the NewObject_Date
		// box it replaces.
		return cell.PutValue_Date(v)
	case int8:
		return cell.PutValue_Int(int32(v))
	case int16:
		return cell.PutValue_Int(int32(v))
	case int32:
		return cell.PutValue_Int(v)
	case uint8:
		return cell.PutValue_Int(int32(v))
	case uint16:
		return cell.PutValue_Int(int32(v))
	case int:
		if v >= math.MinInt32 && v <= math.MaxInt32 {
			return cell.PutValue_Int(int32(v))
		}
	case uint:
		if v <= math.MaxInt32 {
			return cell.PutValue_Int(int32(v))
		}
	case uint32:
		if v <= math.MaxInt32 {
			return cell.PutValue_Int(int32(v))
		}
	}
	obj, err := toObject(value)
	if err != nil {
		return err
	}
	defer asposecells.DeleteObject(obj)
	return cell.PutValue_Object(obj)
}

// applyDateValueFormat sets a date number format on a cell that just received a
// time.Time value. The engine's NewObject_Date writes a plain numeric serial
// without a date format, so without this the cell would be displayed and read
// back as a bare number. Applying a date format makes Excel render it as a date
// and the query package's type detection recognize it as KindDateTime.
func applyDateValueFormat(cell *asposecells.Cell, t time.Time) error {
	style, err := engine.DerivePtr(cell.GetStyle())
	if err != nil {
		return err
	}
	if err := style.SetCustom_String(dateNumberFormat(t)); err != nil {
		return err
	}
	return cell.SetStyle_Style(style)
}

// dateNumberFormat returns a date custom number format for t: a date-only
// format when t has no time-of-day component, otherwise a date-time format.
func dateNumberFormat(t time.Time) string {
	if t.Hour() == 0 && t.Minute() == 0 && t.Second() == 0 && t.Nanosecond() == 0 {
		return "yyyy-mm-dd"
	}
	return "yyyy-mm-dd hh:mm:ss"
}

// SetFormula creates a WorksheetAction that assigns a formula to a specific
// cell. The formula is evaluated when the workbook is calculated; pair it with
// CalculateAll when the result needs to be current before the workbook is
// saved or read back.
//
// Parameters:
//   - row: The zero-based row index of the target cell.
//   - column: The zero-based column index of the target cell.
//   - formula: The formula text, e.g. "=SUM(A1:B1)".
//
// Returns:
//   - WorksheetAction: A function that sets the cell's formula.
func SetFormula(row, column int, formula string) WorksheetAction {
	return func(worksheet *asposecells.Worksheet) error {
		if err := checkCell(row, column); err != nil {
			return err
		}
		cells, err := engine.DerivePtr(worksheet.GetCells())
		if err != nil {
			return err
		}
		cell, err := engine.DerivePtr(cells.Get_Int_Int(int32(row), int32(column)))
		if err != nil {
			return err
		}
		return cell.SetFormula_String(formula)
	}
}

// SetValue creates a WorksheetAction that sets the value for all cells within a specified range.
// Similar to SetCellValue, it handles multiple data types via a type switch.
//
// Parameters:
//   - beginRow: The zero-based starting row index.
//   - beginColumn: The zero-based starting column index.
//   - rows: The number of rows in the range.
//   - columns: The number of columns in the range.
//   - value: The value to apply across the range. Supports the same types as SetCellValue.
//
// Returns:
//   - WorksheetAction: A function that populates the range with the given value.
//     Returns an error if the value type is unsupported.
func SetValue(beginRow, beginColumn, rows, columns int, value interface{}) WorksheetAction {
	return func(worksheet *asposecells.Worksheet) error {
		if err := checkSpan(beginRow, beginColumn, rows, columns); err != nil {
			return err
		}
		cells, err := engine.DerivePtr(worksheet.GetCells())
		if err != nil {
			return err
		}
		cellsRange, err := engine.DerivePtr(cells.CreateRange_Int_Int_Int_Int(int32(beginRow), int32(beginColumn), int32(rows), int32(columns)))
		if err != nil {
			return err
		}
		obj, err := toObject(value)
		if err != nil {
			return err
		}
		// Range.SetValue copies the boxed value into each cell, so the box is
		// freed here under the engine lock rather than left to the binding's
		// finalizer (see putValue for why the finalizer is the wrong owner).
		defer asposecells.DeleteObject(obj)
		if err := cellsRange.SetValue(obj); err != nil {
			return err
		}
		if t, ok := value.(time.Time); ok {
			style, err := engine.DerivePtr(cells.GetStyle())
			if err != nil {
				return err
			}
			if err := style.SetCustom_String(dateNumberFormat(t)); err != nil {
				return err
			}
			return cellsRange.SetStyle_Style(style)
		}
		return nil
	}
}

// toObject converts a supported Go value into the engine's Object type so it
// can be written to a cell or range. Supported types are the integer and
// floating-point sizes, string, bool, and time.Time.
func toObject(value interface{}) (*asposecells.Object, error) {
	switch v := value.(type) {
	case int8:
		return asposecells.NewObject_Integer8(v)
	case uint8:
		return asposecells.NewObject_UInteger16(uint16(v))
	case uint16:
		return asposecells.NewObject_UInteger16(v)
	case uint32:
		return asposecells.NewObject_ULong(uint64(v))
	case uint64:
		return asposecells.NewObject_ULong(v)
	case int16:
		return asposecells.NewObject_Int16(v)
	case int32:
		return asposecells.NewObject_Int(v)
	case int:
		return asposecells.NewObject_Int64(int64(v))
	case int64:
		return asposecells.NewObject_Int64(v)
	case uint:
		return asposecells.NewObject_ULong(uint64(v))
	case float32:
		return asposecells.NewObject_Float(v)
	case float64:
		return asposecells.NewObject_Double(v)
	case string:
		return asposecells.NewObject_String(v)
	case bool:
		return asposecells.NewObject_Bool(v)
	case time.Time:
		return asposecells.NewObject_Date(v)
	default:
		return nil, fmt.Errorf("invalid value %v: %w", value, toolkiterrors.ErrInvalidValue)
	}
}

// SetStyle creates a WorksheetAction that applies formatting to a specific range of cells.
// It retrieves the current style, applies a sequence of StyleActions, and then assigns
// the modified style back to the target range. Follows a "Fail-Fast" principle.
//
// Parameters:
//   - beginRow: The zero-based starting row index.
//   - beginColumn: The zero-based starting column index.
//   - rows: The number of rows in the range.
//   - columns: The number of columns in the range.
//   - actions: A variadic list of StyleAction functions to modify the style properties.
//
// Returns:
//   - WorksheetAction: A function that updates the formatting of the specified range.
func SetStyle(beginRow, beginColumn, rows, columns int, actions ...StyleAction) WorksheetAction {
	return func(worksheet *asposecells.Worksheet) error {
		if err := checkSpan(beginRow, beginColumn, rows, columns); err != nil {
			return err
		}
		cells, err := engine.DerivePtr(worksheet.GetCells())
		if err != nil {
			return err
		}
		cellsStyle, err := engine.DerivePtr(cells.GetStyle())
		if err != nil {
			return err
		}
		for _, action := range actions {
			if err = action(cellsStyle); err != nil {
				return err
			}
		}
		_range, err := engine.DerivePtr(cells.CreateRange_Int_Int_Int_Int(int32(beginRow), int32(beginColumn), int32(rows), int32(columns)))
		if err != nil {
			return err
		}
		return _range.SetStyle_Style(cellsStyle)
	}
}

// Merge creates a WorksheetAction that merges a rectangular region of cells.
//
// Parameters:
//   - beginRow: The zero-based starting row index.
//   - beginColumn: The zero-based starting column index.
//   - rows: The number of rows to merge.
//   - columns: The number of columns to merge.
//   - mergeConflict: If true, allows merging even if it causes conflicts with existing merges.
//
// Returns:
//   - WorksheetAction: A function that performs the cell merge operation.
func Merge(beginRow, beginColumn, rows, columns int, mergeConflict bool) WorksheetAction {
	return func(worksheet *asposecells.Worksheet) error {
		if err := checkSpan(beginRow, beginColumn, rows, columns); err != nil {
			return err
		}
		cells, err := engine.DerivePtr(worksheet.GetCells())
		if err != nil {
			return err
		}
		return cells.Merge_Int_Int_Int_Int_Bool(int32(beginRow), int32(beginColumn), int32(rows), int32(columns), mergeConflict)
	}
}

// UnMerge creates a WorksheetAction that unmerges a previously merged rectangular region of cells.
//
// Parameters:
//   - beginRow: The zero-based starting row index.
//   - beginColumn: The zero-based starting column index.
//   - rows: The number of rows in the merged region.
//   - columns: The number of columns in the merged region.
//
// Returns:
//   - WorksheetAction: A function that splits the merged cells back into individual cells.
func UnMerge(beginRow, beginColumn, rows, columns int) WorksheetAction {
	return func(worksheet *asposecells.Worksheet) error {
		if err := checkSpan(beginRow, beginColumn, rows, columns); err != nil {
			return err
		}
		cells, err := engine.DerivePtr(worksheet.GetCells())
		if err != nil {
			return err
		}
		return cells.UnMerge(int32(beginRow), int32(beginColumn), int32(rows), int32(columns))
	}
}

// InsertRows creates a WorksheetAction that inserts new rows into the worksheet.
//
// Parameters:
//   - beginRow: The zero-based index at which to start inserting rows.
//   - rows: The number of rows to insert.
//   - updateReference: If true, updates references (e.g., formulas, named ranges) in other sheets.
//
// Returns:
//   - WorksheetAction: A function that adds the specified rows.
func InsertRows(beginRow int, rows int, updateReference bool) WorksheetAction {
	return func(worksheet *asposecells.Worksheet) error {
		if rows <= 0 {
			return fmt.Errorf("insert rows: row count %d: %w", rows, toolkiterrors.ErrInvalidCount)
		}
		if err := checkCell(beginRow, 0); err != nil {
			return err
		}
		if int64(beginRow)+int64(rows) > cells.MaxGridRows {
			return fmt.Errorf("inserting %d rows at row %d runs past the worksheet grid: %w",
				rows, beginRow, toolkiterrors.ErrInvalidRange)
		}
		cells, err := engine.DerivePtr(worksheet.GetCells())
		if err != nil {
			return err
		}
		return cells.InsertRows_Int_Int_Bool(int32(beginRow), int32(rows), updateReference)
	}
}

// InsertColumns creates a WorksheetAction that inserts new columns into the worksheet.
//
// Parameters:
//   - beginColumn: The zero-based index at which to start inserting columns.
//   - columns: The number of columns to insert.
//   - updateReference: If true, updates references in other parts of the workbook.
//
// Returns:
//   - WorksheetAction: A function that adds the specified columns.
func InsertColumns(beginColumn int, columns int, updateReference bool) WorksheetAction {
	return func(worksheet *asposecells.Worksheet) error {
		if columns <= 0 {
			return fmt.Errorf("insert columns: column count %d: %w", columns, toolkiterrors.ErrInvalidCount)
		}
		if err := checkCell(0, beginColumn); err != nil {
			return err
		}
		if int64(beginColumn)+int64(columns) > cells.MaxGridCols {
			return fmt.Errorf("inserting %d columns at column %d runs past the worksheet grid: %w",
				columns, beginColumn, toolkiterrors.ErrInvalidRange)
		}
		cells, err := engine.DerivePtr(worksheet.GetCells())
		if err != nil {
			return err
		}
		return cells.InsertColumns_Int_Int_Bool(int32(beginColumn), int32(columns), updateReference)
	}
}

// ClearContents creates a WorksheetAction that clears the values/formulas within a specified range,
// while preserving the existing cell formatting.
//
// Parameters:
//   - beginRow: The zero-based starting row index.
//   - beginColumn: The zero-based starting column index.
//   - rows: The number of rows in the range.
//   - columns: The number of columns in the range.
//
// Returns:
//   - WorksheetAction: A function that empties the contents of the target range.
func ClearContents(beginRow, beginColumn, rows, columns int) WorksheetAction {
	return func(worksheet *asposecells.Worksheet) error {
		if err := checkSpan(beginRow, beginColumn, rows, columns); err != nil {
			return err
		}
		cells, err := engine.DerivePtr(worksheet.GetCells())
		if err != nil {
			return err
		}
		cellsRange, err := engine.DerivePtr(cells.CreateRange_Int_Int_Int_Int(int32(beginRow), int32(beginColumn), int32(rows), int32(columns)))
		if err != nil {
			return err
		}
		return cellsRange.ClearContents()
	}
}

// ClearFormats creates a WorksheetAction that clears the formatting within a specified range,
// while preserving the cell values.
//
// Parameters:
//   - beginRow: The zero-based starting row index.
//   - beginColumn: The zero-based starting column index.
//   - rows: The number of rows in the range.
//   - columns: The number of columns in the range.
//
// Returns:
//   - WorksheetAction: A function that resets the styles of the target range.
func ClearFormats(beginRow, beginColumn, rows, columns int) WorksheetAction {
	return func(worksheet *asposecells.Worksheet) error {
		if err := checkSpan(beginRow, beginColumn, rows, columns); err != nil {
			return err
		}
		cells, err := engine.DerivePtr(worksheet.GetCells())
		if err != nil {
			return err
		}
		cellsRange, err := engine.DerivePtr(cells.CreateRange_Int_Int_Int_Int(int32(beginRow), int32(beginColumn), int32(rows), int32(columns)))
		if err != nil {
			return err
		}
		return cellsRange.ClearFormats()
	}
}

// SetCellValues creates a WorksheetAction that sets values for a range of cells
// starting from the specified row and column. The values are provided as a
// two-dimensional slice, where each inner slice represents a row of values.
//
// Parameters:
//   - beginRow: The zero-based starting row index.
//   - beginColumn: The zero-based starting column index.
//   - values: A 2D slice of values to set. Each inner slice represents a row.
//     Supported value types are the same as SetCellValue: int, int64, float64,
//     string, bool, time.Time, and their unsigned variants.
//
// Returns:
//   - WorksheetAction: A function that populates the specified range with values.
//
// Example:
//
//	err := editor.EditSpreadsheet(source,
//		editor.InWorksheet(0,
//			editor.SetCellValues(0, 0, [][]interface{}{
//				{"Name", "Age", "City"},
//				{"Alice", 30, "New York"},
//				{"Bob", 25, "Los Angeles"},
//			}),
//		))
func SetCellValues(beginRow, beginColumn int, values [][]interface{}) WorksheetAction {
	return func(worksheet *asposecells.Worksheet) error {
		cells, err := engine.DerivePtr(worksheet.GetCells())
		if err != nil {
			return err
		}

		rowCount := len(values)
		if rowCount == 0 {
			return nil
		}

		colCount := 0
		for _, row := range values {
			if len(row) > colCount {
				colCount = len(row)
			}
		}

		if colCount == 0 {
			return nil
		}
		if err := checkSpan(beginRow, beginColumn, rowCount, colCount); err != nil {
			return err
		}

		for r := 0; r < rowCount; r++ {
			for c := 0; c < colCount; c++ {
				var cell *asposecells.Cell
				if r < len(values) && c < len(values[r]) {
					val := values[r][c]
					if val == nil {
						continue
					}
					cell, err = engine.DerivePtr(cells.Get_Int_Int(int32(beginRow+r), int32(beginColumn+c)))
					if err != nil {
						return fmt.Errorf("cell (%d, %d): %w", beginRow+r, beginColumn+c, err)
					}
					if err := putValue(cell, val); err != nil {
						return fmt.Errorf("cell (%d, %d): %w", beginRow+r, beginColumn+c, err)
					}
					if t, ok := val.(time.Time); ok {
						if err := applyDateValueFormat(cell, t); err != nil {
							return fmt.Errorf("cell (%d, %d): %w", beginRow+r, beginColumn+c, err)
						}
					}
				}
			}
		}
		return nil
	}
}

// DeleteRows creates a WorksheetAction that removes rows from the worksheet.
//
// Parameters:
//   - beginRow: The zero-based index of the first row to delete.
//   - rows: The number of rows to remove.
//   - updateReference: If true, updates references in other parts of the workbook.
//
// Returns:
//   - WorksheetAction: A function that deletes the specified rows.
func DeleteRows(beginRow int, rows int, updateReference bool) WorksheetAction {
	return func(worksheet *asposecells.Worksheet) error {
		if rows <= 0 {
			return fmt.Errorf("delete rows: row count %d: %w", rows, toolkiterrors.ErrInvalidCount)
		}
		if beginRow < 0 || beginRow >= cells.MaxGridRows || int64(beginRow)+int64(rows) > cells.MaxGridRows {
			return fmt.Errorf("deleting %d rows at row %d runs outside the worksheet grid: %w",
				rows, beginRow, toolkiterrors.ErrInvalidRange)
		}
		cells, err := engine.DerivePtr(worksheet.GetCells())
		if err != nil {
			return err
		}
		_, err = cells.DeleteRows_Int_Int_Bool(int32(beginRow), int32(rows), updateReference)
		return err
	}
}

// DeleteBlankRows creates a WorksheetAction that removes all completely blank rows
// from the worksheet. A row is considered blank if it contains no data or formatting.
//
// Returns:
//   - WorksheetAction: A function that modifies the worksheet by deleting empty rows.
func DeleteBlankRows() WorksheetAction {
	return func(worksheet *asposecells.Worksheet) error {
		cells, err := engine.DerivePtr(worksheet.GetCells())
		if err != nil {
			return err
		}
		return cells.DeleteBlankRows()
	}
}

// DeleteRange creates a WorksheetAction that deletes a specific range of cells
// and shifts the surrounding cells to fill the empty space.
//
// Parameters:
//   - beginRow: The zero-based starting row index of the range to delete.
//   - beginColumn: The zero-based starting column index of the range to delete.
//   - rows: The number of rows in the range to delete.
//   - columns: The number of columns in the range to delete.
//   - shiftType: A string specifying the direction in which remaining cells should shift.
//     Supported values are "up", "down", "left", and "right" (case-insensitive).
//     An empty string means no shift (ShiftType_None); any other unrecognized
//     value is an error rather than a silent fallback to no shift, because the
//     shift direction decides which cells the deletion consumes.
//
// Returns:
//   - WorksheetAction: A function that deletes the specified cell range and applies the shift.
func DeleteRange(beginRow, beginColumn, rows, columns int, shiftType string) WorksheetAction {
	return func(worksheet *asposecells.Worksheet) error {
		if err := checkSpan(beginRow, beginColumn, rows, columns); err != nil {
			return err
		}
		shift, err := resolveShiftType(shiftType)
		if err != nil {
			return err
		}
		cells, err := engine.DerivePtr(worksheet.GetCells())
		if err != nil {
			return err
		}
		return cells.DeleteRange(int32(beginRow), int32(beginColumn), int32(beginRow+rows-1), int32(beginColumn+columns-1), shift)
	}
}

// resolveShiftType maps a case-insensitive shift direction name to the engine
// enum. The empty string is the caller's way of asking for no shift.
func resolveShiftType(name string) (asposecells.ShiftType, error) {
	switch strings.ToLower(name) {
	case "":
		return asposecells.ShiftType_None, nil
	case "up":
		return asposecells.ShiftType_Up, nil
	case "down":
		return asposecells.ShiftType_Down, nil
	case "left":
		return asposecells.ShiftType_Left, nil
	case "right":
		return asposecells.ShiftType_Right, nil
	default:
		return asposecells.ShiftType_None, fmt.Errorf("shift type %q: %w", name, toolkiterrors.ErrInvalidShiftType)
	}
}

// DeleteColumns creates a WorksheetAction that deletes a specified number of columns
// starting from the given column index.
//
// Parameters:
//   - beginColumn: The zero-based index of the first column to delete.
//   - columns: The total number of columns to delete.
//   - updateReference: A boolean indicating whether references (e.g., formulas, named ranges)
//     in other parts of the workbook should be updated to reflect the deletion.
//
// Returns:
//   - WorksheetAction: A function that deletes the specified columns from the worksheet.
func DeleteColumns(beginColumn int, columns int, updateReference bool) WorksheetAction {
	return func(worksheet *asposecells.Worksheet) error {
		if columns <= 0 {
			return fmt.Errorf("delete columns: column count %d: %w", columns, toolkiterrors.ErrInvalidCount)
		}
		if beginColumn < 0 || beginColumn >= cells.MaxGridCols || int64(beginColumn)+int64(columns) > cells.MaxGridCols {
			return fmt.Errorf("deleting %d columns at column %d runs outside the worksheet grid: %w",
				columns, beginColumn, toolkiterrors.ErrInvalidRange)
		}
		cells, err := engine.DerivePtr(worksheet.GetCells())
		if err != nil {
			return err
		}
		return cells.DeleteColumns_Int_Int_Bool(int32(beginColumn), int32(columns), updateReference)
	}
}

// DeleteBlankColumns creates a WorksheetAction that removes all completely blank columns
// from the worksheet. A column is considered blank if none of its cells contain data or formatting.
//
// Returns:
//   - WorksheetAction: A function that modifies the worksheet by deleting empty columns.
func DeleteBlankColumns() WorksheetAction {
	return func(worksheet *asposecells.Worksheet) error {
		cells, err := engine.DerivePtr(worksheet.GetCells())
		if err != nil {
			return err
		}
		return cells.DeleteBlankColumns()
	}
}

// ---------------------------------------------------------------------------
// Chart operations
//
// A chart is sheet content, so adding and removing one is a worksheet-level
// operation and lives here with the rest of them. Actions that modify an
// existing chart act on the chart itself and live in charts.go.
// ---------------------------------------------------------------------------

// AddChart creates a WorksheetAction that adds a chart to the applied worksheet
// and returns it.
//
// The chart is created over dataRange, a bare A1-style range such as "A1:B5"
// that is resolved against the same worksheet. A range carrying a sheet
// qualifier is rejected: a chart cannot source its data from another worksheet
// through this API.
//
// byColumn selects how the range is read into series. With true the range is
// read down its columns: each column is a series. With false it is read across
// its rows: each row is a series.
//
// With byColumn true the engine also looks at the range's first column, and this
// is worth knowing before choosing a range. When that column holds text and the
// range is at least two columns wide, the engine treats it as the category axis
// rather than as data, so the series come from the remaining columns: "A1:B5"
// over a text column A yields one series, not two, while "A1:C5" yields two. A
// first column of numbers is not consumed this way, and a single-column range is
// never consumed. Pass the category range explicitly with WithChartCategoryData
// when the automatic choice is not what you want.
//
// The chart is placed over the cell rectangle bounded by topRow, leftColumn,
// bottomRow and rightColumn, all zero-based. There is no default position: where
// the chart sits is the caller's to state, and the rectangle is validated the
// same way WithChartBounds validates it. Cover no cells you still need to read,
// since a chart drawn over a table hides it.
//
// The actions are applied to the new chart in order, so a later one overrides an
// earlier one.
//
// Parameters:
//   - chartType: The chart type. See ChartType for the accepted names.
//   - dataRange: The source range, e.g. "A1:B5".
//   - byColumn: Whether each column of dataRange is a series (true) or each row is.
//   - topRow: The zero-based row of the chart's top edge.
//   - leftColumn: The zero-based column of the chart's left edge.
//   - bottomRow: The zero-based row of the chart's bottom edge.
//   - rightColumn: The zero-based column of the chart's right edge.
//   - actions: A variadic list of ChartAction functions to apply to the new chart.
//
// Returns:
//   - WorksheetAction: A function that adds the chart. Returns ErrInvalidChartType
//     for an unknown type name, or ErrInvalidRange when dataRange is not a
//     plottable in-grid range or the rectangle is reversed, negative, zero-area,
//     or outside the worksheet grid.
//
// Example:
//
//	editor.InWorksheet(0, editor.AddChart(
//		editor.ChartTypeColumn, "A1:B5", true, 0, 3, 15, 10,
//		editor.WithChartTitle("Quarterly sales"),
//		editor.WithChartStyle(7),
//	))
func AddChart(chartType ChartType, dataRange string, byColumn bool,
	topRow, leftColumn, bottomRow, rightColumn int, actions ...ChartAction) WorksheetAction {
	return func(worksheet *asposecells.Worksheet) error {
		resolved, err := cells.ResolveChartType(string(chartType))
		if err != nil {
			return err
		}
		chart, err := cells.AddChartChartType(
			worksheet, resolved, dataRange, byColumn,
			topRow, leftColumn, bottomRow, rightColumn)
		if err != nil {
			return err
		}
		for _, action := range actions {
			if err := action(chart); err != nil {
				return err
			}
		}
		return nil
	}
}

// DeleteChart creates a WorksheetAction that removes the worksheet's chart at the
// given index. The charts after it shift down, so deleting index 0 from a sheet
// with two charts leaves the second one at index 0.
//
// Parameters:
//   - index: The zero-based index of the chart to remove.
//
// Returns:
//   - WorksheetAction: A function that removes the chart. Returns
//     ErrChartNotFound when no chart has that index.
func DeleteChart(index int) WorksheetAction {
	return func(worksheet *asposecells.Worksheet) error {
		return cells.DeleteChartAt(worksheet, index)
	}
}

// DeleteAllCharts creates a WorksheetAction that removes every chart from the
// worksheet. It is not an error to call it on a worksheet with no charts.
//
// Returns:
//   - WorksheetAction: A function that clears the sheet's charts.
func DeleteAllCharts() WorksheetAction {
	return func(worksheet *asposecells.Worksheet) error {
		return cells.ClearCharts(worksheet)
	}
}
