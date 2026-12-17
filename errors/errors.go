// Package errors defines sentinel errors returned by the toolkit.
//
// Returned errors are wrapped with %w so callers can classify failures with
// errors.Is / errors.As instead of matching on error message strings. For
// example, a missing input file can be distinguished from an unsupported
// operation:
//
//	err := converter.Convert(datasource.FilePathSource("in.xlsx"), opt,
//		datasource.FilePathSink("out.pdf"))
//	if errors.Is(err, fs.ErrNotExist) {
//		// input file is missing (os errors propagate unchanged)
//	}
//	if errors.Is(err, toolkiterrors.ErrUnsupportedFormat) {
//		// the requested operation has no supported format
//	}
package errors

import "errors"

var (
	// ErrSaveOptionNil is returned when a nil saveoptions.SaveOption is passed
	// to a conversion or merge entry point.
	ErrSaveOptionNil = errors.New("save option is nil")

	// ErrUnsupportedFormat is returned when no output format is registered for
	// the requested file extension. The offending extension is included in the
	// wrapped message.
	ErrUnsupportedFormat = errors.New("unsupported output format")

	// ErrInvalidOutputPath is returned when an output path cannot be used to
	// infer a format, e.g. it has no file extension.
	ErrInvalidOutputPath = errors.New("invalid output path")

	// ErrInvalidSheetID is returned when a worksheet identifier is neither a
	// string (sheet name) nor an integer (sheet index).
	ErrInvalidSheetID = errors.New("invalid sheet identifier")

	// ErrInvalidValue is returned when a value of an unsupported type is
	// written to a cell or range.
	ErrInvalidValue = errors.New("invalid value")

	// ErrInvalidColor is returned when a color is given in an unsupported type.
	ErrInvalidColor = errors.New("invalid color value")

	// ErrInputIsFolder is returned when a file operation receives a directory
	// path where a file is required.
	ErrInputIsFolder = errors.New("input path is a folder, expected a file")

	// ErrWorksheetNotFound is returned when a worksheet is referenced by name
	// but no worksheet with that name exists in the workbook.
	ErrWorksheetNotFound = errors.New("worksheet not found")

	// ErrDataSourceNil is returned when a nil datasource.DataSource is passed
	// to a toolkit entry point.
	ErrDataSourceNil = errors.New("data source is nil")

	// ErrDataSinkNil is returned when a nil datasource.DataSink is passed to a
	// toolkit entry point.
	ErrDataSinkNil = errors.New("data sink is nil")

	// ErrNoSources is returned when a merge entry point receives no input
	// sources, which would otherwise silently produce an empty workbook.
	ErrNoSources = errors.New("no data sources to merge")

	// ErrInvalidWorkbook is returned by a saveoptions.WorkbookApplier when the
	// handle it is asked to write is not a workbook the toolkit can save.
	ErrInvalidWorkbook = errors.New("invalid workbook handle")

	// ErrInvalidSink is returned when a multi-output operation (manipulator.Split)
	// is given a sink that can only accept a single output. Such a sink would
	// silently keep only one worksheet, so the mismatch is reported instead.
	ErrInvalidSink = errors.New("data sink does not accept multiple outputs")

	// ErrInvalidCellRef is returned when a cell reference string (e.g. "B3")
	// cannot be parsed into a cell coordinate.
	ErrInvalidCellRef = errors.New("invalid cell reference")

	// ErrInvalidCount is returned when a row, column, or cell count argument is
	// zero or negative. The engine treats a zero count as a silent no-op, so
	// the toolkit rejects it rather than returning success for a call that
	// changed nothing.
	ErrInvalidCount = errors.New("invalid count")

	// ErrInvalidShiftType is returned when a cell-shift direction name is not
	// one the toolkit recognizes. Accepting an unknown name would silently
	// perform a different destructive edit than the caller asked for.
	ErrInvalidShiftType = errors.New("invalid shift type")

	// ErrRangeTooLarge is returned when a read would materialize more cells than
	// the toolkit is willing to allocate. A range is checked for size before any
	// memory is reserved, so an in-grid but enormous range (e.g. an entire
	// column range) is reported rather than exhausting memory.
	ErrRangeTooLarge = errors.New("range too large")

	// ErrUnsafeSinkName is returned when a DataSink is asked to write under a
	// name that would escape its own destination, e.g. an archive entry or file
	// name containing ".." segments. The name in a multi-output sink comes from
	// the source document's worksheet names, so it is untrusted input.
	ErrUnsafeSinkName = errors.New("unsafe output name")

	// ErrInvalidRange is returned when a cell range has an invalid shape, e.g. a
	// range whose start cell lies below or to the right of its end cell, or an
	// area string with more than one ":" separator.
	ErrInvalidRange = errors.New("invalid cell range")

	// ErrLicenseInvalid is returned when the Aspose.Cells license cannot be
	// created or applied (e.g. the file is missing, unreadable, or invalid).
	ErrLicenseInvalid = errors.New("invalid license")

	// ErrColumnNotFound is returned when a struct field mapped by a row reader
	// (query.ReadRows) has no matching column in the worksheet's header row, or
	// when the header row is empty so no column mapping can be established.
	ErrColumnNotFound = errors.New("column not found in header row")

	// ErrNameNotFound is returned when a named range is referenced by name but
	// no such name exists in the workbook.
	ErrNameNotFound = errors.New("named range not found")

	// ErrChartNotFound is returned when a chart is referenced by an index that
	// is out of range for the target worksheet.
	ErrChartNotFound = errors.New("chart not found")

	// ErrInvalidChartType is returned when a chart type name is not one the
	// engine recognizes.
	ErrInvalidChartType = errors.New("invalid chart type")

	// ErrInvalidChartStyle is returned when a chart style number falls outside
	// the engine's supported 1..48 range.
	ErrInvalidChartStyle = errors.New("invalid chart style")

	// ErrInvalidChartPosition is returned when a chart legend position name is
	// not one the engine recognizes.
	ErrInvalidChartPosition = errors.New("invalid chart legend position")

	// ErrInvalidChartSize is returned when a chart export requests an unusable
	// pixel size: a negative width or height, or exactly one of the two set
	// while the other is left at zero. The engine's SetDesiredSize requires
	// both, so a half-specified size cannot be honored and is rejected rather
	// than silently guessed.
	ErrInvalidChartSize = errors.New("invalid chart export size")

	// ErrPictureAddFailed is returned when an image cannot be embedded into a
	// worksheet, e.g. the engine rejects the data as an undecodable image or
	// hands back no picture collection.
	ErrPictureAddFailed = errors.New("picture could not be added")

	// ErrValidationNotFound is returned when a data validation is referenced by
	// an index that is out of range for the target worksheet.
	ErrValidationNotFound = errors.New("validation not found")

	// ErrInvalidValidationType is returned when a validation type name is not
	// one the engine recognizes.
	ErrInvalidValidationType = errors.New("invalid validation type")

	// ErrInvalidOperatorType is returned when an operator type name is not one
	// the engine recognizes.
	ErrInvalidOperatorType = errors.New("invalid operator type")

	// ErrConditionNotFound is returned when a conditional formatting condition
	// is referenced by an index that is out of range.
	ErrConditionNotFound = errors.New("condition not found")

	// ErrInvalidFormatConditionType is returned when a format condition type
	// name is not one the engine recognizes.
	ErrInvalidFormatConditionType = errors.New("invalid format condition type")

	// ErrInvalidIconSetType is returned when an icon set type name is not one
	// the engine recognizes.
	ErrInvalidIconSetType = errors.New("invalid icon set type")

	// ErrInvalidFontUnderline is returned when a font underline style name is
	// not one the engine recognizes. Falling back to None would silently drop
	// an underline the caller asked for.
	ErrInvalidFontUnderline = errors.New("invalid font underline")

	// ErrInvalidTextAlignment is returned when a text alignment name is not one
	// the engine recognizes. Falling back to General would silently discard an
	// alignment the caller asked for.
	ErrInvalidTextAlignment = errors.New("invalid text alignment")

	// ErrXMLMapNotFound is returned when an XML export names an XML map the
	// workbook does not define, or the workbook defines none at all. The engine
	// answers a request for a missing map with empty output and no error, so
	// without this check the caller gets a successful-looking zero-byte write.
	ErrXMLMapNotFound = errors.New("xml map not found")

	// ErrXMLMapAmbiguous is returned when an XML export names no XML map and the
	// workbook defines more than one, so there is no single obvious choice.
	ErrXMLMapAmbiguous = errors.New("xml map is ambiguous")

	// ErrInvalidEnumValue is returned when an option is given the name of an
	// engine enum member that does not exist. Option names are matched
	// case- and punctuation-insensitively, so only a genuine miss reaches this
	// error. It is an error rather than a fallback to the engine's default
	// because the engine enumerates its own members: a name it does not
	// recognize is a request for something that is not there, and substituting
	// another value silently is how a typo becomes a wrong document.
	ErrInvalidEnumValue = errors.New("invalid enum value")

	// ErrHyperlinkNotFound is returned when a hyperlink read names a cell that
	// carries no hyperlink, or when the worksheet exposes no usable hyperlink
	// collection at all.
	ErrHyperlinkNotFound = errors.New("hyperlink not found")
)
