// Command features is a tour of the worksheet features added in v26.12.0:
// hyperlinks, autofilter, pivot tables, and shape reads.
//
// It builds a small sales report in one edit pass — a data table with an
// autofilter, a documentation hyperlink, and a picture on the "Data" sheet,
// plus a pivot table summarizing the data on the "Report" sheet — writes it to
// examples/features/out/report.xlsx, and reads everything back through the
// query package. Reads target worksheets by index, which is immune to the
// evaluation-mode worksheet-name corruption described in the README; the
// pivot's sheet-qualified source ("Data!A1:C7") is resolved at creation time,
// when the sheet name is exact.
package main

import (
	"bytes"
	"fmt"
	"image"
	"image/color"
	"image/png"
	"log"
	"os"

	"github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/datasource"
	"github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/editor"
	examples "github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/examples/common"
	"github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/query"
)

func main() {
	defer examples.Cleanup()

	if err := examples.SetLicense(); err != nil {
		log.Printf("license: %v", err)
	}
	if err := os.MkdirAll(examples.OutDir("features"), 0o755); err != nil {
		examples.Fatal(err)
	}

	seed, err := datasource.NewEmptyWorkbook()
	if err != nil {
		examples.Fatal(err)
	}

	// --- Build the report: one edit pass, saved straight to disk ------------
	out := examples.OutPath("features", "report.xlsx")
	err = editor.EditSpreadsheetToSink(
		seed,
		datasource.FilePathSink(out),
		editor.WithAddWorksheet("Data"),
		editor.InWorksheet("Data",
			editor.SetCellValue(0, 0, "Region"),
			editor.SetCellValue(0, 1, "Product"),
			editor.SetCellValue(0, 2, "Amount"),
			editor.SetCellValue(1, 0, "North"),
			editor.SetCellValue(1, 1, "Widget"),
			editor.SetCellValue(1, 2, 120),
			editor.SetCellValue(2, 0, "South"),
			editor.SetCellValue(2, 1, "Widget"),
			editor.SetCellValue(2, 2, 90),
			editor.SetCellValue(3, 0, "North"),
			editor.SetCellValue(3, 1, "Gadget"),
			editor.SetCellValue(3, 2, 310),
			editor.SetCellValue(4, 0, "East"),
			editor.SetCellValue(4, 1, "Gadget"),
			editor.SetCellValue(4, 2, 60),
			editor.SetCellValue(5, 0, "West"),
			editor.SetCellValue(5, 1, "Widget"),
			editor.SetCellValue(5, 2, 240),
			editor.SetCellValue(6, 0, "South"),
			editor.SetCellValue(6, 1, "Gadget"),
			editor.SetCellValue(6, 2, 150),
			// Filter the Amount column (offset 2 inside the range) to >100.
			editor.SetAutoFilter("A1:C7", editor.WithFilterCriteria(2, ">100")),
			// A documentation link in E1, spanning one cell.
			editor.AddHyperlink(0, 4, "https://docs.aspose.com/cells/",
				editor.WithLinkText("Aspose.Cells docs"),
				editor.WithScreenTip("open the documentation")),
			// A small logo below the table, so ReadShapes has something to find.
			editor.AddPicture(9, 0, logoPNG()),
		),
		editor.WithAddWorksheet("Report"),
		editor.InWorksheet("Report",
			editor.AddPivotTable("Data!A1:C7", "A1", "SalesPivot",
				editor.WithPivotRowFields("Region"),
				editor.WithPivotDataField("Amount", "sum")),
		),
	)
	if err != nil {
		examples.Fatalf("build report: %v", err)
	}
	fmt.Println("wrote", out)

	// --- Read everything back ------------------------------------------------
	// Sheet indices: 0 = the empty default sheet, 1 = Data, 2 = Report.
	src := datasource.FilePathSource(out)
	data := query.WithSheetIndex(1)
	report := query.WithSheetIndex(2)

	link, err := query.ReadCellHyperlink(src, "E1", data)
	if err != nil {
		examples.Fatalf("read hyperlink: %v", err)
	}
	fmt.Printf("hyperlink at E1: %s (%q, tip %q), anchor (%d,%d) %dx%d\n",
		link.Address, link.TextToDisplay, link.ScreenTip,
		link.Row, link.Column, link.RowCount, link.ColumnCount)

	state, err := query.ReadAutoFilter(src, data)
	if err != nil {
		examples.Fatalf("read autofilter: %v", err)
	}
	fmt.Printf("autofilter: enabled=%v range=%s buttons=%v\n",
		state.Enabled, state.Range, state.ShowFilterButton)

	shapes, err := query.ReadShapes(src, data)
	if err != nil {
		examples.Fatalf("read shapes: %v", err)
	}
	for _, s := range shapes {
		fmt.Printf("shape: type=%s name=%q anchor=(%d,%d)-(%d,%d)\n",
			s.Type, s.Name, s.UpperLeftRow, s.UpperLeftColumn,
			s.LowerRightRow, s.LowerRightColumn)
	}

	tables, err := query.ReadPivotTables(src, report)
	if err != nil {
		examples.Fatalf("read pivot tables: %v", err)
	}
	for _, pt := range tables {
		fmt.Printf("pivot %q anchored at (%d,%d): rows=%v cols=%v page=%v data=%v\n",
			pt.Name, pt.Row, pt.Column, pt.RowFields, pt.ColumnFields,
			pt.PageFields, pt.DataFields)
	}

	log.Println("features complete; report written to examples/features/out/report.xlsx")
}

// logoPNG renders a tiny 8x8 solid-color PNG so the example is self-contained
// (no image file needed in examples/data).
func logoPNG() []byte {
	img := image.NewRGBA(image.Rect(0, 0, 8, 8))
	for y := 0; y < 8; y++ {
		for x := 0; x < 8; x++ {
			img.Set(x, y, color.RGBA{R: 0x33, G: 0x66, B: 0x99, A: 0xFF})
		}
	}
	var buf bytes.Buffer
	if err := png.Encode(&buf, img); err != nil {
		log.Fatalf("encode logo png: %v", err)
	}
	return buf.Bytes()
}
