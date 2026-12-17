// Command report-from-db exports "database" query results to an XLSX report
// with a header row and an autofilter.
//
// The order slice stands in for a database/sql result set; in your program,
// scan rows.Next() into the same struct and everything else stays the same.
//
// Run it from a repository checkout:
//
//	cd examples/report-from-db && go run .
package main

import (
	"fmt"
	"log"
	"os"
	"time"

	"github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/core"
	"github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/datasource"
	"github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/editor"
)

// order is one query result row. The excel tags become the column headers.
type order struct {
	ID       int       `excel:"order_id"`
	Customer string    `excel:"customer"`
	Amount   float64   `excel:"amount"`
	Ordered  time.Time `excel:"ordered_at"`
}

func main() {
	os.Exit(run())
}

func run() int {
	defer core.Cleanup() // required by engine v26.10.0; os.Exit skips defers
	if err := core.SetLicense(os.Getenv("LicenseFilePath")); err != nil {
		log.Print(err)
		return 1
	}

	rows := []order{
		{1001, "Acme Corp", 1250.00, time.Date(2026, 11, 3, 0, 0, 0, 0, time.UTC)},
		{1002, "Globex", 320.50, time.Date(2026, 11, 4, 0, 0, 0, 0, time.UTC)},
		{1003, "Initech", 990.00, time.Date(2026, 11, 4, 0, 0, 0, 0, time.UTC)},
		{1004, "Umbrella", 88.20, time.Date(2026, 11, 6, 0, 0, 0, 0, time.UTC)},
		{1005, "Hooli", 2100.00, time.Date(2026, 11, 7, 0, 0, 0, 0, time.UTC)},
	}

	seed, err := datasource.NewEmptyWorkbook()
	if err != nil {
		log.Print(err)
		return 1
	}

	out := "out/report.xlsx"
	// One call writes the header row and every struct field as a column.
	if err := editor.WriteRows(seed, datasource.FilePathSink(out), rows,
		editor.WithSheetIndex(0), editor.WithWriteHeader(true)); err != nil {
		log.Print(err)
		return 1
	}

	// Second pass: put an autofilter over the table (header + data) with a
	// default criterion on the amount column, so the file opens ready to
	// filter. FilePathSink replaces the file atomically.
	area := fmt.Sprintf("A1:D%d", len(rows)+1)
	if err := editor.EditSpreadsheetToSink(
		datasource.FilePathSource(out), datasource.FilePathSink(out),
		editor.InWorksheet(0, editor.SetAutoFilter(area, editor.WithFilterCriteria(2, ">500"))),
	); err != nil {
		log.Print(err)
		return 1
	}

	log.Printf("wrote %s: %d rows, autofilter %s", out, len(rows), area)
	return 0
}
