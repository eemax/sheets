package xlsx

import (
	"encoding/xml"
	"fmt"
	"path/filepath"
	"strings"

	"github.com/xuri/excelize/v2"
)

var workbookTypes = map[string]string{
	".xlsx": excelize.ContentTypeSheetML,
	".xlsm": excelize.ContentTypeMacro,
	".xltx": excelize.ContentTypeTemplate,
	".xltm": excelize.ContentTypeTemplateMacro,
}

// newExcelize is the start of every new workbook, including a conversion.
// Writing to a buffer (not SaveAs) leaves the template's type, author and
// dates in place. Name only the application, which madeHere checks.
func newExcelize(name string) *excelize.File {
	var opts []excelize.Options
	if inMemory() {
		// A long sheet streams through a temporary file unless none can be made.
		opts = append(opts, excelize.Options{TmpDir: "/held-in-memory/nowhere"})
	}
	f := excelize.NewFile(opts...)
	f.Pkg.Store(appPart, []byte(xml.Header+`<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>sheets</Application></Properties>`))
	f.Pkg.Store("docProps/core.xml", []byte(xml.Header+`<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"/>`))
	if ct := workbookTypes[strings.ToLower(filepath.Ext(name))]; ct != "" {
		for i, part := range f.ContentTypes.Overrides {
			if part.PartName == "/xl/workbook.xml" {
				f.ContentTypes.Overrides[i].ContentType = ct
			}
		}
	}
	return f
}

func (o *opening) wrongType(name string) *Refusal {
	const part = "[Content_Types].xml"
	r := &Refusal{kind: "type", Where: part, Do: "recover a copy with its original content types or save a new copy from the source program"}
	if o.file(part) == nil {
		r.Why = "the file has no list of content types"
		return r
	}
	ct, _ := (&bookParts{p: o.p}).typeOf(o.wbPath)
	ext := strings.ToLower(filepath.Ext(name))
	for suffix, typ := range workbookTypes {
		if strings.EqualFold(ct, typ) {
			if suffix == ext || workbookTypes[ext] == "" {
				return nil
			}
			r.Why = fmt.Sprintf("the file name ends in %s but the workbook's content type is %s", ext, suffix)
			r.Do = "give a copy the extension " + suffix
			return r
		}
	}
	r.Why = "there is no workbook content type for " + o.wbPath
	return r
}
