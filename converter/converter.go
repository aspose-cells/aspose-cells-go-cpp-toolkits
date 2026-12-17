// Package converter converts spreadsheets between formats.
//
// It drives the Aspose.Cells engine over a datasource.DataSource input and
// writes the result to a datasource.DataSink, so the caller chooses the output
// shape (file, writer, or in-memory bytes) by picking the sink rather than a
// separate entry point. Format selection is delegated to a
// saveoptions.SaveOption, so every supported target format shares the same
// entry point.
package converter

import (
	"fmt"

	engine "github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/internal/aspose/engine"

	"github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/datasource"
	toolkiterrors "github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/errors"
	cells "github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/internal/aspose/cells"
	"github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/saveoptions"
	asposecells "github.com/aspose-cells/aspose-cells-go-cpp/v26"
)

// Option configures a conversion.
type Option func(*options)

type options struct {
	load cells.LoadOptions
}

func defaultOptions() *options { return &options{} }

func applyOptions(cfg *options, opts []Option) {
	for _, opt := range opts {
		if opt != nil {
			opt(cfg)
		}
	}
}

// WithPassword opens a password-protected source workbook with password. The
// source is read once and saved directly, so the password does not have to be
// supplied again for the write half of the conversion.
func WithPassword(password string) Option {
	return func(o *options) { o.load.Password = password }
}

// Convert converts a spreadsheet from the given data source into the format
// described by opt and writes the result to sink.
//
// Parameters:
//   - source: A data source implementing the datasource.DataSource interface,
//     which provides the input spreadsheet content (e.g., from a file,
//     in-memory buffer, HTTP URL, etc.).
//   - opt: Conversion options that define the output format and behavior,
//     implementing the saveoptions.SaveOption interface (e.g., PDFSaveOption,
//     XLSXSaveOption, CSVSaveOption, etc.).
//   - sink: The output destination implementing datasource.DataSink. Use
//     datasource.FilePathSink for a file, datasource.WriterSink for an
//     io.Writer, or datasource.BytesSink to capture the result as bytes.
//
// Example:
//
//	save_option := pdf.New(pdf.WithOnePagePerSheet(true))
//	err := converter.Convert(datasource.FilePathSource("examples/data/BookText.xlsx"),
//		save_option, datasource.FilePathSink("out/output2.pdf"))
func Convert(source datasource.DataSource, opt saveoptions.SaveOption, sink datasource.DataSink, opts ...Option) error {
	engine.LockEngine()
	defer engine.UnlockEngine()
	cfg := defaultOptions()
	applyOptions(cfg, opts)
	if opt == nil {
		return toolkiterrors.ErrSaveOptionNil
	}
	if source == nil {
		return toolkiterrors.ErrDataSourceNil
	}
	if sink == nil {
		return toolkiterrors.ErrDataSinkNil
	}
	var result []byte
	var err error
	if applier, ok := opt.(saveoptions.WorkbookApplier); ok {
		// Load once and save the live workbook: no serialize/reload cycle, and
		// load options (the source password) reach the one load there is.
		var workbook *asposecells.Workbook
		workbook, err = cells.GetWorkbookWithDataSourceAndOptions(source, cfg.load)
		if err != nil {
			// Returned unwrapped: callers use os.IsNotExist on a missing input
			// path, and that predicate does not see through a fmt wrap.
			return err
		}
		defer engine.CloseWorkbook(workbook)
		result, err = applier.SaveWorkbook(workbook)
	} else {
		var data []byte
		data, err = cells.ReadSource(source)
		if err != nil {
			return err
		}
		if cfg.load.Password != "" {
			// A SaveOption that only implements Apply opens the bytes itself, so
			// decrypt here and hand it plain bytes.
			var workbook *asposecells.Workbook
			workbook, err = cells.OpenWorkbookData(data, cfg.load)
			if err != nil {
				return fmt.Errorf("load source: %w", err)
			}
			data, err = cells.WorkbookToByteData(workbook)
			engine.CloseWorkbook(workbook)
			if err != nil {
				return fmt.Errorf("load source: %w", err)
			}
		}
		result, err = opt.Apply(data)
	}
	if err != nil {
		return fmt.Errorf("convert to %s: %w", opt.GetFormat(), err)
	}
	if err := sink.Write("", result); err != nil {
		return fmt.Errorf("write %s output: %w", opt.GetFormat(), err)
	}
	return nil
}
