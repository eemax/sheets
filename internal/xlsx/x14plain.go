package xlsx

import (
	"reflect"

	"github.com/xuri/excelize/v2"
)

// plainValidations makes ordinary validations of the ones a sheet has in
// Excel 2010's extension list (where that version put a list read from another
// sheet), as they are after the edits so far. Every later version writes and
// reads them as ordinary ones. excelize does not list those of the extension,
// so an edit of the validations themselves, or of cells that take theirs along,
// would leave them behind.
func (e *Editor) plainValidations(sheet string) error {
	_, ws, err := e.worksheetPart(sheet)
	if err != nil {
		return err
	}
	ext := ws.FieldByName("ExtLst")
	if ext.IsNil() {
		return nil
	}
	list := ext.Elem().FieldByName("Ext")
	b := []byte(list.String())
	if !x14DvEl.Match(b) {
		return nil
	}
	b = moveX14Validations(b, e.patches.x14Rules[sheet])
	delete(e.patches.x14Rules, sheet)
	var dvs []*excelize.DataValidation
	for _, m := range x14Validation.FindAllSubmatch(b, -1) {
		if dv := dataValidationOf(m[1], m[2]); dv != nil {
			dvs = append(dvs, dv)
		}
	}
	b = x14DvsEmpty.ReplaceAll(x14DvEl.ReplaceAll(b, nil), nil)
	if len(b) == 0 {
		ext.Set(reflect.Zero(ext.Type()))
	} else {
		list.SetString(string(b))
	}
	for _, dv := range dvs {
		if err := e.f.AddDataValidation(sheet, dv); err != nil {
			return err
		}
	}
	return nil
}

// dataValidationOf reads a validation of the extension list: its attributes
// and what it holds.
func dataValidationOf(attrs, body []byte) *excelize.DataValidation {
	a := attrsOf("<v " + string(attrs) + ">")
	at := xmSqref.FindSubmatch(body)
	if at == nil {
		return nil
	}
	on := func(name string) bool { return a[name] == "1" || a[name] == "true" }
	text := func(name string) *string {
		v, ok := a[name]
		if !ok {
			return nil
		}
		v = unescapeXML(v)
		return &v
	}
	dv := &excelize.DataValidation{
		AllowBlank: on("allowBlank"), ShowDropDown: on("showDropDown"), ShowErrorMessage: on("showErrorMessage"), ShowInputMessage: on("showInputMessage"),
		Error: text("error"), ErrorStyle: text("errorStyle"), ErrorTitle: text("errorTitle"), Prompt: text("prompt"), PromptTitle: text("promptTitle"),
		Operator: a["operator"], Type: a["type"], Sqref: string(at[2]),
	}
	for _, m := range ruleFormulaEl.FindAllSubmatch(body, -1) {
		f := tagEl.ReplaceAllString(string(m[2]), "")
		switch string(m[1]) {
		case "formula1":
			dv.Formula1 = f
		case "formula2":
			dv.Formula2 = f
		}
	}
	return dv
}
