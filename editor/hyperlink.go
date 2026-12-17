package editor

import (
	cells "github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/internal/aspose/cells"
	asposecells "github.com/aspose-cells/aspose-cells-go-cpp/v26"
)

// HyperlinkOption configures AddHyperlink.
type HyperlinkOption func(*hyperlinkConfig)

type hyperlinkConfig struct {
	rows      int
	cols      int
	text      string
	screenTip string
}

func defaultHyperlinkConfig() *hyperlinkConfig {
	return &hyperlinkConfig{rows: 1, cols: 1}
}

// WithLinkSpan sets the cell rectangle the hyperlink covers: it starts at the
// AddHyperlink cell and spans rows rows and cols columns. Both values must be
// at least 1.
func WithLinkSpan(rows, cols int) HyperlinkOption {
	return func(c *hyperlinkConfig) { c.rows, c.cols = rows, cols }
}

// WithLinkText sets the text displayed in the anchored cells. The empty
// string (the default) leaves the engine default, which displays the address.
func WithLinkText(text string) HyperlinkOption {
	return func(c *hyperlinkConfig) { c.text = text }
}

// WithScreenTip sets the tooltip shown when the pointer rests on the link.
func WithScreenTip(tip string) HyperlinkOption {
	return func(c *hyperlinkConfig) { c.screenTip = tip }
}

// AddHyperlink creates a WorksheetAction that adds a hyperlink to address,
// anchored at the zero-based cell (row, column) and covering that one cell by
// default. address is any hyperlink target — a URL, a mailto:, or an internal
// reference such as "'Sheet2'!A1".
//
// An empty address is rejected with ErrInvalidValue; a span smaller than 1x1
// with ErrInvalidCount; an anchor or span reaching off the grid with
// ErrInvalidRange.
//
// Example:
//
//	editor.InWorksheet(0, editor.AddHyperlink(1, 1, "https://example.com",
//		editor.WithLinkText("Example"), editor.WithScreenTip("docs"),
//		editor.WithLinkSpan(1, 2)))
func AddHyperlink(row, column int, address string, opts ...HyperlinkOption) WorksheetAction {
	cfg := defaultHyperlinkConfig()
	for _, opt := range opts {
		if opt != nil {
			opt(cfg)
		}
	}
	return func(worksheet *asposecells.Worksheet) error {
		return cells.AddHyperlinkAt(worksheet, row, column, cfg.rows, cfg.cols, address, cfg.text, cfg.screenTip)
	}
}
