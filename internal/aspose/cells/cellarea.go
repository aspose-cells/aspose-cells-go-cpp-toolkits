package cells

import (
	asposecells "github.com/aspose-cells/aspose-cells-go-cpp/v26"
)

// CellAreaA1 renders one engine CellArea as a toolkit A1-style range
// ("A1:C3"). The engine's own CellArea.ToString returns a diagnostic form —
// "Aspose.Cells.CellArea(A1:C3)[0,0,2,2]" — which is not the notation the
// query readers document, so the corners are read and re-rendered instead.
//
// The area handle must already be disarmed when it came with a finalizer;
// this function only reads it.
func CellAreaA1(area *asposecells.CellArea) (string, error) {
	startRow, err := area.Get_StartRow()
	if err != nil {
		return "", err
	}
	endRow, err := area.Get_EndRow()
	if err != nil {
		return "", err
	}
	startCol, err := area.Get_StartColumn()
	if err != nil {
		return "", err
	}
	endCol, err := area.Get_EndColumn()
	if err != nil {
		return "", err
	}
	return Area{
		Start: CellRef{Row: int(startRow), Col: int(startCol)},
		End:   CellRef{Row: int(endRow), Col: int(endCol)},
	}.String(), nil
}
