// Package manipulator merges and splits spreadsheets.
//
// Merge combines multiple input sources into one workbook; Split exports every
// worksheet of a workbook as a standalone file. Both write their result to a
// datasource.DataSink, so the caller picks the output shape (file, writer,
// bytes, folder, or zip archive) by choosing the sink.
package manipulator

import (
	"fmt"

	engine "github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/internal/aspose/engine"

	"github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/datasource"
	toolkiterrors "github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/errors"
	cells "github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/internal/aspose/cells"
	"github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/saveoptions"
)

// Merge combines multiple spreadsheets into a single workbook in the format
// described by opt and writes the result to sink.
//
// Parameters:
//   - source: The data sources implementing the datasource.DataSource
//     interface, which provide the input spreadsheets content (e.g., from
//     files, in-memory buffers, etc.).
//   - opt: Output options defining the merged workbook's format and behavior,
//     implementing the saveoptions.SaveOption interface.
//   - sink: The output destination implementing datasource.DataSink.
//
// Example:
//
//	save_option := html.New(html.WithExportImagesAsBase64(true), html.WithSaveAsSingleFile(true))
//	mergedDataSource := []datasource.DataSource{
//		datasource.FilePathSource("examples/data/BookText.xlsx"),
//		datasource.FilePathSource("examples/data/EmployeeSalesSummary.xlsx"),
//	}
//	err := manipulator.Merge(mergedDataSource, save_option,
//		datasource.FilePathSink("out/mergedOutput2.html"))
func Merge(sources []datasource.DataSource, opt saveoptions.SaveOption, sink datasource.DataSink) error {
	engine.LockEngine()
	defer engine.UnlockEngine()
	if opt == nil {
		return toolkiterrors.ErrSaveOptionNil
	}
	if sink == nil {
		return toolkiterrors.ErrDataSinkNil
	}
	if len(sources) == 0 {
		return toolkiterrors.ErrNoSources
	}
	newWorkbook, err := engine.NewWorkbook()
	if err != nil {
		return err
	}
	defer engine.CloseWorkbook(newWorkbook)
	worksheets, err := engine.Derive(newWorkbook.GetWorksheets())
	if err != nil {
		return err
	}
	err = worksheets.RemoveAt_Int(0)
	if err != nil {
		return err
	}
	for i := 0; i < len(sources); i++ {
		if sources[i] == nil {
			return fmt.Errorf("source %d is nil: %w", i, toolkiterrors.ErrDataSourceNil)
		}
		workbook, err := cells.GetWorkbookWithDataSource(sources[i])
		if err != nil {
			return fmt.Errorf("source %d: %w", i, err)
		}
		// Released when Merge returns, not at the end of this iteration: on the
		// chance that Combine references the source's worksheets rather than
		// copying them, the source has to outlive the combined workbook's save.
		defer engine.CloseWorkbook(workbook)
		err = newWorkbook.Combine(workbook)
		if err != nil {
			return fmt.Errorf("combine source %d: %w", i, err)
		}
	}

	outData, err := saveWorkbookBytes(opt, newWorkbook)
	if err != nil {
		return err
	}
	return sink.Write("", outData)
}
