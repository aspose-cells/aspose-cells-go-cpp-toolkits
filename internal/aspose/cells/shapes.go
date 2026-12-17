package cells

import (
	"fmt"

	engine "github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/internal/aspose/engine"
	"github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/internal/aspose/enums"
	asposecells "github.com/aspose-cells/aspose-cells-go-cpp/v26"
)

// Shapes returns the worksheet's shape collection. The handle is derived and
// disarmed so the binding's finalizer cannot free a worksheet-owned object
// from the GC goroutine.
func Shapes(ws *asposecells.Worksheet) (*asposecells.ShapeCollection, error) {
	shapes, err := engine.Derive(ws.GetShapes())
	if err != nil {
		return nil, err
	}
	if shapes == nil {
		return nil, fmt.Errorf("worksheet returned no shape collection")
	}
	null, err := shapes.IsNull()
	if err != nil {
		return nil, err
	}
	if null {
		return nil, fmt.Errorf("worksheet returned no shape collection")
	}
	return shapes, nil
}

// ShapeSnapshot holds one drawing object in plain Go values.
type ShapeSnapshot struct {
	Name string
	// Type is the stable display name of the engine's MsoDrawingType, e.g.
	// "TextBox", "Picture", "Chart", "Rectangle".
	Type            string
	Text            string
	AlternativeText string
	// Anchor cells, zero-based and inclusive.
	UpperLeftRow     int
	UpperLeftColumn  int
	LowerRightRow    int
	LowerRightColumn int
}

// ListShapes snapshots every shape on the worksheet, in collection order.
func ListShapes(ws *asposecells.Worksheet) ([]ShapeSnapshot, error) {
	shapes, err := Shapes(ws)
	if err != nil {
		return nil, err
	}
	count, err := shapes.GetCount()
	if err != nil {
		return nil, err
	}
	out := make([]ShapeSnapshot, 0, count)
	for i := int32(0); i < count; i++ {
		shape, err := engine.DerivePtr(shapes.Get_Int(i))
		if err != nil {
			return nil, err
		}
		snap, err := ReadShapeSnapshot(shape)
		if err != nil {
			return nil, err
		}
		out = append(out, snap)
	}
	return out, nil
}

// ReadShapeSnapshot copies one shape into plain values. The handle must
// already be disarmed; the snapshot does not retain it.
func ReadShapeSnapshot(shape *asposecells.Shape) (ShapeSnapshot, error) {
	var snap ShapeSnapshot
	drawingType, err := shape.GetMsoDrawingType()
	if err != nil {
		return snap, err
	}
	name, err := shape.GetName()
	if err != nil {
		return snap, err
	}
	text, err := shape.GetText()
	if err != nil {
		return snap, err
	}
	alt, err := shape.GetAlternativeText()
	if err != nil {
		return snap, err
	}
	ulr, err := shape.GetUpperLeftRow()
	if err != nil {
		return snap, err
	}
	ulc, err := shape.GetUpperLeftColumn()
	if err != nil {
		return snap, err
	}
	lrr, err := shape.GetLowerRightRow()
	if err != nil {
		return snap, err
	}
	lrc, err := shape.GetLowerRightColumn()
	if err != nil {
		return snap, err
	}
	return ShapeSnapshot{
		Name:             name,
		Type:             enums.MsoDrawingTypeName(drawingType),
		Text:             text,
		AlternativeText:  alt,
		UpperLeftRow:     int(ulr),
		UpperLeftColumn:  int(ulc),
		LowerRightRow:    int(lrr),
		LowerRightColumn: int(lrc),
	}, nil
}
