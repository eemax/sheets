package sheets

import "testing"

func TestUndoStepRoutes(t *testing.T) {
	w, err := New("Costs.xlsx")
	if err != nil {
		t.Fatal(err)
	}
	w = run(t, w, "set", "Costs!A1", "1", "Costs!A2", "2").After
	insert := "rows insert Costs!60"
	script := `workbook.getWorksheet("Costs").getRange("60:60").insert("Down")`
	for _, cmd := range []Command{
		Cmd("rows", "insert", "Costs!60"),
		Cmd("do", insert),
		Cmd("script", "-e", script),
	} {
		t.Run(cmd.Words[0], func(t *testing.T) {
			c := run(t, w, cmd.Words...)
			if !c.UndoStep() || c.Changed() || !c.Way.Moves() {
				t.Errorf("insert: step=%t, changed=%t, way=%v", c.UndoStep(), c.Changed(), c.Way.Steps())
			}
			old, now := Place{"Costs", 60, 1}, Place{"Costs", 61, 1}
			if got, ok := c.Way.To(old); !ok || got != now {
				t.Errorf("after insert: %v -> %v (%t)", old, got, ok)
			}
			h, err := NewHistory(w).Then(c)
			if err != nil {
				t.Fatal(err)
			}
			h, err = h.Then(run(t, h.Now(), "set", "Costs!A61", "4"))
			if err != nil {
				t.Fatal(err)
			}
			without, err := h.Without(0)
			if err != nil {
				t.Fatal(err)
			}
			if got, ok := h.WayTo(without).To(now); !ok || got != old || without.Now().Cell(old).Number != 4 {
				t.Errorf("after undo: %v -> %v (%t), A60=%v", now, got, ok, without.Now().Cell(old))
			}
			dry := Cmd(append(cmd.Words, "--dry-run")...)
			if c := run(t, w, dry.Words...); c.UndoStep() || c.Way.Moves() {
				t.Errorf("dry run: step=%t, way=%v", c.UndoStep(), c.Way.Steps())
			}
			mixed, err := w.Run(dry, Cmd("set", "Costs!A2", "7"))
			if err != nil {
				t.Fatal(err)
			}
			if !mixed.UndoStep() || mixed.Way.Moves() {
				t.Errorf("dry run then set: step=%t, way=%v", mixed.UndoStep(), mixed.Way.Steps())
			}
		})
	}
	for _, cmd := range []Command{
		Cmd("sheet", "rename", "Costs", "Costs"),
		Cmd("do", "sheet rename Costs Costs"),
		Cmd("script", "-e", `workbook.getWorksheet("Costs").setName("Costs")`),
		Cmd("do", insert+" --dry-run"),
	} {
		if c := run(t, w, cmd.Words...); c.UndoStep() || c.Way.Moves() {
			t.Errorf("%v: changed=%t, way=%v", cmd, c.Changed(), c.Way.Steps())
		}
	}
	if c := run(t, w, "sheet", "rename", "Costs", "costs"); !c.UndoStep() || !c.Way.Moves() {
		t.Errorf("case change: changed=%t, way=%v", c.Changed(), c.Way.Steps())
	}
	if c := run(t, w, "do", insert+" --dry-run", "set Costs!A2 7"); !c.UndoStep() || c.Way.Moves() {
		t.Errorf("dry line then set: changed=%t, way=%v", c.Changed(), c.Way.Steps())
	}
}
