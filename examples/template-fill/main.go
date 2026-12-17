// Command template-fill loads a template workbook, fills its dynamic cells,
// and saves the result under a new name — the report-generation pattern.
//
// It creates out/template.xlsx on the first run so the sample is
// self-contained; in your program the template is the file your business
// already produces.
//
// Run it from a repository checkout:
//
//	cd examples/template-fill && go run .
package main

import (
	"errors"
	"log"
	"os"

	"github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/core"
	"github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/datasource"
	"github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/editor"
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
		templatePath = "out/template.xlsx"
		outputPath   = "out/invoice.xlsx"
	)

	// Step 1: stand in for an existing template — fixed labels, empty value
	// cells that the fill pass below populates.
	if _, err := os.Stat(templatePath); errors.Is(err, os.ErrNotExist) {
		seed, err := datasource.NewEmptyWorkbook()
		if err != nil {
			log.Print(err)
			return 1
		}
		if err := editor.EditSpreadsheetToSink(seed, datasource.FilePathSink(templatePath),
			editor.InWorksheet(0,
				editor.SetCellValue(0, 0, "INVOICE"),
				editor.SetStyle(0, 0, 1, 1,
					editor.WithFontIsBold(true), editor.WithFontSize(16)),
				editor.SetCellValue(2, 0, "Customer:"),
				editor.SetCellValue(3, 0, "Amount:"),
				editor.SetCellValue(5, 0, "Thank you for your business."),
			)); err != nil {
			log.Print(err)
			return 1
		}
		log.Println("created template", templatePath)
	}

	// Step 2: fill the template's dynamic cells and save a copy. Everything
	// else — labels, styles, layout — is carried over from the template.
	customer, amount := "Acme Corp", 1250.00
	if err := editor.EditSpreadsheetToSink(
		datasource.FilePathSource(templatePath), datasource.FilePathSink(outputPath),
		editor.InWorksheet(0,
			editor.SetCellValue(2, 1, customer),
			editor.SetCellValue(3, 1, amount),
		)); err != nil {
		log.Print(err)
		return 1
	}

	log.Printf("wrote %s: customer=%s amount=%.2f", outputPath, customer, amount)
	return 0
}
