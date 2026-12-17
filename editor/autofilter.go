package editor

import (
	"fmt"

	toolkiterrors "github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/errors"
	cells "github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/internal/aspose/cells"
	asposecells "github.com/aspose-cells/aspose-cells-go-cpp/v26"
)

// AutoFilterOption configures SetAutoFilter.
type AutoFilterOption func(*autoFilterConfig)

type autoFilterConfig struct {
	criteria []filterCriterion
}

type filterCriterion struct {
	field    int
	criteria string
}

// WithFilterCriteria adds a column criterion to the filter: field is the
// zero-based column offset inside the filter range, and criteria is the
// engine's filter string for that column — a plain value ("Smith") matches
// equal cells, and operator forms (">100", "<>0") compare. Criteria apply in
// the order given.
func WithFilterCriteria(field int, criteria string) AutoFilterOption {
	return func(c *autoFilterConfig) {
		c.criteria = append(c.criteria, filterCriterion{field: field, criteria: criteria})
	}
}

// SetAutoFilter creates a WorksheetAction that applies the worksheet's
// autofilter over an A1-style area — header row plus data, e.g. "A1:C10" —
// and refreshes it, so row visibility reflects the filter immediately. The
// area must lie inside the worksheet grid.
//
// Example:
//
//	editor.InWorksheet(0,
//		editor.SetAutoFilter("A1:C10", editor.WithFilterCriteria(1, ">100")))
func SetAutoFilter(area string, opts ...AutoFilterOption) WorksheetAction {
	cfg := &autoFilterConfig{}
	for _, opt := range opts {
		if opt != nil {
			opt(cfg)
		}
	}
	return func(worksheet *asposecells.Worksheet) error {
		parsed, err := cells.ParseAreaWithinGrid(area)
		if err != nil {
			return err
		}
		for _, c := range cfg.criteria {
			if c.field < 0 {
				return fmt.Errorf("filter field index %d is negative: %w", c.field, toolkiterrors.ErrInvalidValue)
			}
		}
		af, err := cells.AutoFilter(worksheet)
		if err != nil {
			return err
		}
		if err := af.SetRange_String(parsed.String()); err != nil {
			return fmt.Errorf("set autofilter range %q: %w", parsed.String(), err)
		}
		for _, c := range cfg.criteria {
			if err := af.Filter(int32(c.field), c.criteria); err != nil {
				return fmt.Errorf("filter field %d criteria %q: %w", c.field, c.criteria, err)
			}
		}
		if _, err := af.Refresh(); err != nil {
			return fmt.Errorf("apply autofilter: %w", err)
		}
		return nil
	}
}

// RemoveAutoFilter creates a WorksheetAction that removes the worksheet's
// autofilter and restores every row it hid.
func RemoveAutoFilter() WorksheetAction {
	return func(worksheet *asposecells.Worksheet) error {
		return worksheet.RemoveAutoFilter()
	}
}
