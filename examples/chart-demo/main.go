// Command chart-demo builds a small table and adds a preset-styled column
// chart over it, saved as a workbook.
//
// Run it from a repository checkout:
//
//	cd examples/chart-demo && go run .
package main

import (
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

	seed, err := datasource.NewEmptyWorkbook()
	if err != nil {
		log.Print(err)
		return 1
	}

	out := "out/chart.xlsx"
	err = editor.EditSpreadsheetToSink(seed, datasource.FilePathSink(out),
		editor.InWorksheet(0,
			// Data: A1:C5 — header row plus four regions.
			editor.SetCellValue(0, 0, "Region"),
			editor.SetCellValue(0, 1, "Q1"),
			editor.SetCellValue(0, 2, "Q2"),
			editor.SetCellValue(1, 0, "North"),
			editor.SetCellValue(1, 1, 120),
			editor.SetCellValue(1, 2, 150),
			editor.SetCellValue(2, 0, "South"),
			editor.SetCellValue(2, 1, 90),
			editor.SetCellValue(2, 2, 130),
			editor.SetCellValue(3, 0, "East"),
			editor.SetCellValue(3, 1, 160),
			editor.SetCellValue(3, 2, 140),
			editor.SetCellValue(4, 0, "West"),
			editor.SetCellValue(4, 1, 70),
			editor.SetCellValue(4, 2, 110),
			// Chart: column type over A1:C5, series by column, placed from
			// row 6 spanning to row 24 and columns 0..10, preset-styled.
			editor.AddChart(editor.ChartTypeColumn, "A1:C5", true, 6, 0, 24, 10,
				editor.WithChartPreset(editor.SalesPerformance),
				editor.WithChartTitle("Quarterly Sales"),
			),
		))
	if err != nil {
		log.Print(err)
		return 1
	}

	log.Println("wrote", out)
	return 0
}
