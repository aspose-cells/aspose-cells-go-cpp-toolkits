// Command hello-world writes two cells and styles one of them — the smallest
// end-to-end use of the toolkit.
//
// Run it from a repository checkout:
//
//	cd examples/hello-world && go run .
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
	// From engine v26.10.0 the native library must be released before exit;
	// os.Exit in main skips defers, so the defer lives here.
	defer core.Cleanup()

	// With no license configured the engine runs in evaluation mode
	// (watermarked output, a 100-load budget per process).
	if err := core.SetLicense(os.Getenv("LicenseFilePath")); err != nil {
		log.Print(err)
		return 1
	}

	seed, err := datasource.NewEmptyWorkbook()
	if err != nil {
		log.Print(err)
		return 1
	}

	// FilePathSink creates the parent directory and writes atomically
	// (temp file + rename), so there is no MkdirAll and no os.WriteFile here.
	out := "out/hello.xlsx"
	err = editor.EditSpreadsheetToSink(seed, datasource.FilePathSink(out),
		editor.InWorksheet(0,
			editor.SetCellValue(0, 0, "Hello, Excel!"),
			editor.SetCellValue(2, 0, "bold 14pt, blue on yellow"),
			editor.SetStyle(2, 0, 1, 1,
				editor.WithFontIsBold(true),
				editor.WithFontSize(14),
				editor.WithFontColor("#336699"),
				editor.WithBackgroundColor("#FFEB9C"),
			),
			editor.SetCellValue(3, 0, 42),
		))
	if err != nil {
		log.Print(err)
		return 1
	}
	log.Println("wrote", out)
	return 0
}
