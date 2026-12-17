// Command xlsx-to-pdf converts a spreadsheet file to PDF.
//
// It creates out/input.xlsx on the first run so the sample is self-contained;
// in your program the input is any .xlsx you already have.
//
// Run it from a repository checkout:
//
//	cd examples/xlsx-to-pdf && go run .
package main

import (
	"errors"
	"log"
	"os"

	"github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/converter"
	"github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/core"
	"github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/datasource"
	"github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/editor"
	"github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/saveoptions/pdf"
)

func main() {
	os.Exit(run())
}

func run() int {
	defer core.Cleanup() // required by engine v26.10.0; os.Exit skips defers
	if err := core.SetLicense(os.Getenv("LicenseFilePath")); err != nil {
		log.Print(err)
		return 1
	}

	const (
		inputPath  = "out/input.xlsx"
		outputPath = "out/input.pdf"
	)

	// Provide an input on the first run.
	if _, err := os.Stat(inputPath); errors.Is(err, os.ErrNotExist) {
		seed, err := datasource.NewEmptyWorkbook()
		if err != nil {
			log.Print(err)
			return 1
		}
		if err := editor.EditSpreadsheetToSink(seed, datasource.FilePathSink(inputPath),
			editor.InWorksheet(0,
				editor.SetCellValue(0, 0, "Item"), editor.SetCellValue(0, 1, "Qty"),
				editor.SetCellValue(1, 0, "Widget"), editor.SetCellValue(1, 1, 12),
				editor.SetCellValue(2, 0, "Gadget"), editor.SetCellValue(2, 1, 3),
			)); err != nil {
			log.Print(err)
			return 1
		}
		log.Println("created input", inputPath)
	}

	// The whole conversion: a file source, a format option, a file sink.
	if err := converter.Convert(
		datasource.FilePathSource(inputPath),
		pdf.New(pdf.WithOnePagePerSheet(true)),
		datasource.FilePathSink(outputPath),
	); err != nil {
		log.Print(err)
		return 1
	}

	log.Println("wrote", outputPath)
	return 0
}
