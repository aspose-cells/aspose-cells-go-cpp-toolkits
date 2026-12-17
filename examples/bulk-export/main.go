// Command bulk-export writes a large table — 50,000 rows — to a workbook and
// reports how long it took.
//
// The output goes through a datasource.FilePathSink: the engine saves straight
// into a temporary file and renames it into place, so the serialized document
// never passes through the Go heap. Peak memory is the row slice plus the
// engine's workbook, not a second copy of the output.
//
// Run it from a repository checkout:
//
//	cd examples/bulk-export && go run .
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

// product is one output row; five columns map to five struct fields.
type product struct {
	SKU      string  `excel:"sku"`
	Name     string  `excel:"name"`
	Category string  `excel:"category"`
	Price    float64 `excel:"price"`
	Stock    int     `excel:"stock"`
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

	const rowCount = 50_000
	rows := make([]product, rowCount)
	for i := range rows {
		rows[i] = product{
			SKU:      fmt.Sprintf("SKU-%06d", i),
			Name:     fmt.Sprintf("Product %d", i),
			Category: []string{"tools", "hardware", "office"}[i%3],
			Price:    float64(i%1000) * 1.25,
			Stock:    i % 500,
		}
	}

	seed, err := datasource.NewEmptyWorkbook()
	if err != nil {
		log.Print(err)
		return 1
	}

	out := "out/products.xlsx"
	start := time.Now()
	if err := editor.WriteRows(seed, datasource.FilePathSink(out), rows,
		editor.WithSheetIndex(0), editor.WithWriteHeader(true)); err != nil {
		log.Print(err)
		return 1
	}
	elapsed := time.Since(start)

	log.Printf("wrote %s: %d rows x 5 cols in %s (%.0f rows/s)",
		out, rowCount, elapsed.Round(time.Millisecond), float64(rowCount)/elapsed.Seconds())
	return 0
}
