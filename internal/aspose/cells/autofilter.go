package cells

import (
	"fmt"

	engine "github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/internal/aspose/engine"
	asposecells "github.com/aspose-cells/aspose-cells-go-cpp/v26"
)

// AutoFilter returns the worksheet's autofilter object. Every worksheet has
// one — whether a filter range is actually set is reported by
// Worksheet.GetHasAutofilter. The handle is derived and disarmed: it is
// worksheet-owned, so it must never be freed by a finalizer or by the caller.
func AutoFilter(ws *asposecells.Worksheet) (*asposecells.AutoFilter, error) {
	af, err := engine.Derive(ws.GetAutoFilter())
	if err != nil {
		return nil, err
	}
	if af == nil {
		return nil, fmt.Errorf("worksheet returned no autofilter object")
	}
	null, err := af.IsNull()
	if err != nil {
		return nil, err
	}
	if null {
		return nil, fmt.Errorf("worksheet returned no autofilter object")
	}
	return af, nil
}

// AutoFilterSnapshot holds a worksheet's autofilter state in plain Go values.
type AutoFilterSnapshot struct {
	Enabled bool
	// Range is the A1-style filter range, e.g. "A1:C10"; empty when no filter
	// is set.
	Range            string
	ShowFilterButton bool
}

// ReadAutoFilterSnapshot reads the worksheet's autofilter state. A worksheet
// without a filter reports Enabled=false and an empty Range rather than an
// error.
func ReadAutoFilterSnapshot(ws *asposecells.Worksheet) (AutoFilterSnapshot, error) {
	enabled, err := ws.GetHasAutofilter()
	if err != nil {
		return AutoFilterSnapshot{}, err
	}
	if !enabled {
		return AutoFilterSnapshot{}, nil
	}
	af, err := AutoFilter(ws)
	if err != nil {
		return AutoFilterSnapshot{}, err
	}
	rng, err := af.GetRange()
	if err != nil {
		return AutoFilterSnapshot{}, err
	}
	showButton, err := af.GetShowFilterButton()
	if err != nil {
		return AutoFilterSnapshot{}, err
	}
	return AutoFilterSnapshot{Enabled: true, Range: rng, ShowFilterButton: showButton}, nil
}
