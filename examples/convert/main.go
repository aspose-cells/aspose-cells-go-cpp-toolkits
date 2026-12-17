// Command convert demonstrates converting a spreadsheet between formats using
// the converter package and the saveoptions format packages.
//
// It converts the sample workbook examples/data/BookText.xlsx through the
// sink-based converter.Convert, choosing the output shape by picking a sink:
//
//   - datasource.BytesSink:    spreadsheet -> []byte (PDF with options)
//   - datasource.WriterSink:   spreadsheet -> io.Writer (Markdown, CSV)
//   - datasource.FilePathSink: spreadsheet -> file (CSV, JSON, XLSX, HTML)
//
// Outputs are written to examples/convert/out.
package main

import (
	"log"
	"os"
	"path/filepath"

	"github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/converter"
	"github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/datasource"
	examples "github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/examples/common"
	"github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/formats"
	_ "github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/register"
	"github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/saveoptions/markdown"
	"github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/saveoptions/ooxml"
	"github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/saveoptions/pdf"
)

func main() {
	defer examples.Cleanup()

	if err := examples.SetLicense(); err != nil {
		log.Printf("license: %v", err)
	}
	if err := os.MkdirAll(examples.OutDir("convert"), 0o755); err != nil {
		examples.Fatal(err)
	}

	// The sample workbook lives in examples/data so the command is
	// self-contained; pass a path as an argument to convert your own file.
	input := examples.DataPath("BookText.xlsx")
	if len(os.Args) > 1 {
		input = os.Args[1]
	}
	source := datasource.FilePathSource(input)

	// Spreadsheet -> []byte: PDF with a functional option via a BytesSink.
	var pdfSink datasource.BytesSink
	if err := converter.Convert(source, pdf.New(pdf.WithOnePagePerSheet(true)), &pdfSink); err != nil {
		examples.Fatalf("convert to pdf: %v", err)
	}
	if err := os.WriteFile(examples.OutPath("convert", "report.pdf"), pdfSink.Bytes(), 0o644); err != nil {
		examples.Fatal(err)
	}

	// Spreadsheet -> io.Writer: Markdown streamed straight to a file via a
	// WriterSink.
	file, err := os.Create(examples.OutPath("convert", "report.md"))
	if err != nil {
		examples.Fatal(err)
	}
	defer file.Close()
	if err := converter.Convert(source, markdown.New(markdown.WithClearData(true)), datasource.NewWriterSink(file)); err != nil {
		examples.Fatalf("convert to markdown: %v", err)
	}

	// Spreadsheet -> file: resolve the output format from the extension, then
	// hand a FilePathSink to Convert.
	for _, out := range []string{examples.OutPath("convert", "report.csv"), examples.OutPath("convert", "report.json")} {
		ext := filepath.Ext(out)[1:]
		opt := formats.Get(ext)
		if opt == nil {
			examples.Fatalf("no registered format for %q", ext)
		}
		if err := converter.Convert(source, opt, datasource.FilePathSink(out)); err != nil {
			examples.Fatalf("convert to %s: %v", ext, err)
		}
	}

	// An XLSX copy keeps the workbook structure through the ooxml option.
	if err := converter.Convert(source, ooxml.New(), datasource.FilePathSink(examples.OutPath("convert", "copy.xlsx"))); err != nil {
		examples.Fatalf("convert to xlsx: %v", err)
	}

	// CSV streamed straight into an io.Writer via a WriterSink.
	csvFile, err := os.Create(examples.OutPath("convert", "stream.csv"))
	if err != nil {
		examples.Fatal(err)
	}
	csvOpt := formats.Get("csv")
	if csvOpt == nil {
		examples.Fatal(`no registered format for "csv"`)
	}
	if err := converter.Convert(source, csvOpt, datasource.NewWriterSink(csvFile)); err != nil {
		examples.Fatalf("convert to writer: %v", err)
	}
	csvFile.Close()

	// HTML written by the engine straight to its destination file.
	htmlOpt := formats.Get("html")
	if htmlOpt == nil {
		examples.Fatal(`no registered format for "html"`)
	}
	if err := converter.Convert(source, htmlOpt, datasource.FilePathSink(examples.OutPath("convert", "page.html"))); err != nil {
		examples.Fatalf("convert to html: %v", err)
	}

	log.Println("conversion complete; outputs written to examples/convert/out")
}
