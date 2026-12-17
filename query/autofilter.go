package query

import (
	"github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/datasource"
	toolkiterrors "github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/errors"
	cells "github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/internal/aspose/cells"
	engine "github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/internal/aspose/engine"
)

// AutoFilterState is a worksheet's autofilter state in toolkit-native values.
// It is a snapshot: reading it does not keep any engine object alive.
type AutoFilterState struct {
	// Enabled reports whether a filter range is set on the worksheet.
	Enabled bool
	// Range is the A1-style filter range, e.g. "A1:C10"; empty when Enabled
	// is false.
	Range string
	// ShowFilterButton reports whether the drop-down filter buttons are shown
	// in the header row.
	ShowFilterButton bool
}

// ReadAutoFilter reads the selected worksheet's autofilter state. A worksheet
// without a filter reports Enabled=false and an empty Range rather than an
// error.
//
// Example:
//
//	state, err := query.ReadAutoFilter(
//		datasource.FilePathSource("data.xlsx"), query.WithSheetIndex(0))
func ReadAutoFilter(source datasource.DataSource, opts ...Option) (AutoFilterState, error) {
	engine.LockEngine()
	defer engine.UnlockEngine()
	cfg := defaultOptions()
	applyOptions(cfg, opts)
	if source == nil {
		return AutoFilterState{}, toolkiterrors.ErrDataSourceNil
	}
	workbook, err := cells.GetWorkbookWithDataSourceAndOptions(source, cfg.load)
	if err != nil {
		return AutoFilterState{}, err
	}
	defer engine.CloseWorkbook(workbook)
	ws, err := sheetFor(cfg, workbook)
	if err != nil {
		return AutoFilterState{}, err
	}
	snap, err := cells.ReadAutoFilterSnapshot(ws)
	if err != nil {
		return AutoFilterState{}, err
	}
	return AutoFilterState{
		Enabled:          snap.Enabled,
		Range:            snap.Range,
		ShowFilterButton: snap.ShowFilterButton,
	}, nil
}
