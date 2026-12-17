// Package json provides a SaveOption and configuration options for exporting
// spreadsheets as JSON data.
package json

import (
	toolkiterrors "github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/errors"
	"github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/formats"
	engine "github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/internal/aspose/engine"
	enums "github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/internal/aspose/enums"
	refs "github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/internal/aspose/refs"
	saveoptions "github.com/aspose-cells/aspose-cells-go-cpp-toolkits/v26/saveoptions"
	asposecells "github.com/aspose-cells/aspose-cells-go-cpp/v26"
)

// Config holds the native-typed option values for Json save options.
//
// Pointer fields carry presence semantics: a nil pointer means the option
// was never set (so the native default is kept), while a non-nil pointer
// means the caller explicitly requested the value, including zero/false.
type Config struct {
	exportStylePool          *bool
	exportHyperlinkType      *string
	skipEmptyRows            *bool
	sheetIndexes             []int32
	schemas                  []string
	exportArea               *string
	hasHeaderRow             *bool
	exportAsString           *bool
	indent                   *string
	exportNestedStructure    *bool
	exportEmptyCells         *bool
	alwaysExportAsJsonObject *bool
	toExcelStruct            *bool
	saveoptions.CommonConfig
}

// Apply processes the given source byte slice as a Json file and returns the converted output.
// This method satisfies the saveoptions.SaveOption (or equivalent) interface, enabling Json-specific export logic.
//
// Parameters:
// - source: A byte slice representing the input spreadsheet or data source. The implementation may interpret
// this as an intermediate format (e.g., XLSX or CSV bytes) and convert it into Json format.
//
// Returns:
// - []byte: The resulting Json file content as a byte slice.
// - error: error information.
func (c *Config) Apply(source []byte) ([]byte, error) {
	engine.LockEngine()
	defer engine.UnlockEngine()
	workbook, err := engine.OpenWorkbook(source)
	if err != nil {
		return nil, err
	}
	defer engine.CloseWorkbook(workbook)
	return c.saveWorkbook(workbook)
}

// SaveWorkbook implements saveoptions.WorkbookApplier: it saves workbook in
// this config's target format without reloading it from serialized bytes.
func (c *Config) SaveWorkbook(workbook any) ([]byte, error) {
	engine.LockEngine()
	defer engine.UnlockEngine()
	wb, ok := workbook.(*asposecells.Workbook)
	if !ok || wb == nil {
		return nil, toolkiterrors.ErrInvalidWorkbook
	}
	return c.saveWorkbook(wb)
}

// saveWorkbook builds the native save options from c and writes workbook. The
// caller holds the engine lock.
func (c *Config) saveWorkbook(workbook *asposecells.Workbook) ([]byte, error) {
	opts, err := asposecells.NewJsonSaveOptions()
	if err != nil {
		return nil, err
	}
	// exportArea is freed after the options object on return (defer order):
	// the setter stores the native pointer, so the area must outlive the save.
	var exportArea *asposecells.CellArea
	defer func() {
		if exportArea != nil {
			asposecells.DeleteCellArea(exportArea)
		}
	}()
	defer asposecells.DeleteJsonSaveOptions(opts)
	if c.exportStylePool != nil {
		if err := opts.SetExportStylePool(*c.exportStylePool); err != nil {
			return nil, err
		}
	}
	if c.exportHyperlinkType != nil {
		value, err := enums.JsonExportHyperlinkType(*c.exportHyperlinkType)
		if err != nil {
			return nil, err
		}
		if err := opts.SetExportHyperlinkType(value); err != nil {
			return nil, err
		}
	}
	if c.skipEmptyRows != nil {
		if err := opts.SetSkipEmptyRows(*c.skipEmptyRows); err != nil {
			return nil, err
		}
	}
	if c.sheetIndexes != nil {
		if err := opts.SetSheetIndexes(c.sheetIndexes); err != nil {
			return nil, err
		}
	}
	if c.schemas != nil {
		if err := opts.SetSchemas(c.schemas); err != nil {
			return nil, err
		}
	}
	if c.exportArea != nil {
		area, err := refs.ParseAreaWithinGrid(*c.exportArea)
		if err != nil {
			return nil, err
		}
		cellArea, err := asposecells.CellArea_CreateCellArea_Int_Int_Int_Int(
			int32(area.Start.Row), int32(area.Start.Col), int32(area.End.Row), int32(area.End.Col),
		)
		if err != nil {
			return nil, err
		}
		// The setter passes the native pointer through, so the area is kept
		// until the save returns and freed deterministically in the deferred
		// cleanup above (registered before the options' own cleanup, so it runs
		// after it) rather than left to a GC finalizer.
		if err := opts.SetExportArea(cellArea); err != nil {
			asposecells.DeleteCellArea(cellArea)
			return nil, err
		}
		exportArea = cellArea
	}
	if c.hasHeaderRow != nil {
		if err := opts.SetHasHeaderRow(*c.hasHeaderRow); err != nil {
			return nil, err
		}
	}
	if c.exportAsString != nil {
		if err := opts.SetExportAsString(*c.exportAsString); err != nil {
			return nil, err
		}
	}
	if c.indent != nil {
		if err := opts.SetIndent(*c.indent); err != nil {
			return nil, err
		}
	}
	if c.exportNestedStructure != nil {
		if err := opts.SetExportNestedStructure(*c.exportNestedStructure); err != nil {
			return nil, err
		}
	}
	if c.exportEmptyCells != nil {
		if err := opts.SetExportEmptyCells(*c.exportEmptyCells); err != nil {
			return nil, err
		}
	}
	if c.alwaysExportAsJsonObject != nil {
		if err := opts.SetAlwaysExportAsJsonObject(*c.alwaysExportAsJsonObject); err != nil {
			return nil, err
		}
	}
	if c.toExcelStruct != nil {
		if err := opts.SetToExcelStruct(*c.toExcelStruct); err != nil {
			return nil, err
		}
	}
	if err := c.ApplyCommon(opts); err != nil {
		return nil, err
	}
	saveOption := opts.ToSaveOptions()
	result, err := workbook.Save_SaveOptions(saveOption)
	if err != nil {
		return nil, err
	}
	return result, nil
}
func (c *Config) GetFormat() string {
	return "json"
}

type Option func(*Config)

func init() {
	formats.Register("json", func() saveoptions.SaveOption {
		return New()
	})
}

// New creates a new instance of json save options
//
// The New function creates an instance of json SaveOption using the Functional Options Pattern. This function accepts a variable number of Option function parameters, and each Option function modifies the configuration of SaveOption.
//
// Parameters:
//
//	opts ... Option - A variable number of option functions used to configure SaveOption
//
// Return value:
// json SaveOption - Configured instance of the saved option
//
// Usage example:
//
// create default options
//
//	opts := New()
//
// create an instance with custom options
//
//	opts := New(
//	    WithExportAsString(true),
//	    WithCachedFileFolder("D:\\cached_folder"),
//	    WithClearData(true),
//
// )
//
// // use the option to perform the save operation
//
//	err := SaveFile(data, opts)
//
// Precautions:
// - If no options are provided, return the default configured SaveOption
// - Options are applied in the order provided, and the later applied options will overwrite the previous Settings All Option functions are thread-safe, but the SaveOption instance itself is not
//
// Related types:
//
//	type Option func(*Config)
//	type Config struct { ...  }
func New(opts ...Option) saveoptions.SaveOption {

	cfg := &Config{}

	for _, o := range opts {
		o(cfg)
	}

	return cfg
}

func WithExportStylePool(value bool) Option {
	return func(c *Config) {
		c.exportStylePool = &value
	}
}

// WithExportHyperlinkType sets the export hyperlink type: "address",
// "displayString", or "htmlString".
func WithExportHyperlinkType(value string) Option {
	return func(c *Config) {
		c.exportHyperlinkType = &value
	}
}
func WithSkipEmptyRows(value bool) Option {
	return func(c *Config) {
		c.skipEmptyRows = &value
	}
}

func WithSheetIndexes(value []int32) Option {
	return func(c *Config) {
		c.sheetIndexes = value
	}
}
func WithSchemas(value []string) Option {
	return func(c *Config) {
		c.schemas = value
	}
}

// WithExportArea limits the export to an Excel-style area such as "A1:C3", or
// a single cell such as "B2". The area must lie inside the worksheet grid: an
// area outside it, one spelled backwards ("C3:A1"), or one that is not an area
// at all is reported as ErrInvalidRange / ErrInvalidCellRef, because the engine
// accepts an off-grid area and then exports nothing at all.
func WithExportArea(value string) Option {
	return func(c *Config) {
		c.exportArea = &value
	}
}
func WithHasHeaderRow(value bool) Option {
	return func(c *Config) {
		c.hasHeaderRow = &value
	}
}

func WithExportAsString(value bool) Option {
	return func(c *Config) {
		c.exportAsString = &value
	}
}

func WithIndent(value string) Option {
	return func(c *Config) {
		c.indent = &value
	}
}

func WithExportNestedStructure(value bool) Option {
	return func(c *Config) {
		c.exportNestedStructure = &value
	}
}

func WithExportEmptyCells(value bool) Option {
	return func(c *Config) {
		c.exportEmptyCells = &value
	}
}

func WithAlwaysExportAsJsonObject(value bool) Option {
	return func(c *Config) {
		c.alwaysExportAsJsonObject = &value
	}
}

func WithToExcelStruct(value bool) Option {
	return func(c *Config) {
		c.toExcelStruct = &value
	}
}

func WithClearData(value bool) Option {
	return func(c *Config) {
		c.ClearData = &value
	}
}

func WithCachedFileFolder(value string) Option {
	return func(c *Config) {
		c.CachedFileFolder = &value
	}
}

func WithValidateMergedAreas(value bool) Option {
	return func(c *Config) {
		c.ValidateMergedAreas = &value
	}
}

func WithMergeAreas(value bool) Option {
	return func(c *Config) {
		c.MergeAreas = &value
	}
}

func WithCreateDirectory(value bool) Option {
	return func(c *Config) {
		c.CreateDirectory = &value
	}
}

func WithSortNames(value bool) Option {
	return func(c *Config) {
		c.SortNames = &value
	}
}

func WithSortExternalNames(value bool) Option {
	return func(c *Config) {
		c.SortExternalNames = &value
	}
}

func WithRefreshChartCache(value bool) Option {
	return func(c *Config) {
		c.RefreshChartCache = &value
	}
}

func WithCheckExcelRestriction(value bool) Option {
	return func(c *Config) {
		c.CheckExcelRestriction = &value
	}
}

func WithUpdateSmartArt(value bool) Option {
	return func(c *Config) {
		c.UpdateSmartArt = &value
	}
}

func WithEncryptDocumentProperties(value bool) Option {
	return func(c *Config) {
		c.EncryptDocumentProperties = &value
	}
}
