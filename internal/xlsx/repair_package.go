package xlsx

import (
	"path"
	"strings"
)

// check --fix can drop an identical declaration and a dangling image
// relationship unused by its owner. Other relationships (including
// properties and settings) may be implicit. Leave them for the producer.
func (res *CheckResult) repairPackage(data []byte) error {
	if res.Data != nil {
		data = res.Data
	}
	o, err := openPackage(data)
	if err != nil {
		return err
	}
	parts := map[string][]byte{}
	if b, err := o.p.raw(typesFile); err == nil {
		if root, err := readNode(b); err == nil {
			seen := map[string]bool{}
			n := len(root.kids)
			root.keep(func(v *node) bool {
				if !v.is("Default") && !v.is("Override") {
					return true
				}
				key := string(v.part())
				if seen[key] {
					return false
				}
				seen[key] = true
				return true
			})
			if n != len(root.kids) {
				parts[strings.ToLower(typesFile)] = root.part()
				res.Repaired += n - len(root.kids)
			}
		}
	}
	for key, f := range o.p.files {
		if !strings.HasSuffix(key, ".rels") || (!strings.HasPrefix(key, "xl/worksheets/") && !strings.HasPrefix(key, "xl/drawings/")) {
			continue
		}
		dir := path.Dir(path.Dir(f.Name))
		rels, err := o.p.rels(f.Name, dir)
		if err != nil {
			continue
		}
		unused := map[string]bool{}
		ids := map[string]bool{}
		for _, r := range rels {
			if ids[r.ID] || r.ID == "" {
				unused = nil
				break
			}
			ids[r.ID] = true
			if r.Type == docRelNS+"/image" && r.TargetMode != "External" && !o.p.hasTarget(r.Target) {
				unused[r.ID] = true
			}
		}
		if len(unused) == 0 {
			continue
		}
		owner := path.Join(dir, strings.TrimSuffix(path.Base(f.Name), ".rels"))
		if !strings.HasSuffix(owner, ".xml") {
			continue
		}
		if err := o.drawingLinks(owner, func(_, id string) { delete(unused, id) }); err != nil || len(unused) == 0 {
			continue
		}
		root, err := o.picturePart(parts, f.Name)
		if err != nil {
			continue
		}
		n := len(root.kids)
		root.keep(func(v *node) bool { return !v.is("Relationship") || !unused[v.get("Id")] })
		if n != len(root.kids) {
			parts[key] = root.part()
			res.Repaired += n - len(root.kids)
		}
	}
	if len(parts) > 0 {
		fixed, err := repackParts(data, parts, true)
		if err != nil {
			return err
		}
		if err = verifyChange(data, fixed, nil); err != nil {
			return err
		}
		res.Data = fixed
		o, err = openPackage(fixed)
		if err != nil {
			return err
		}
	}
	o.inspectPackage(func(problem error) { res.PackageLeft = append(res.PackageLeft, problem.Error()) })
	return nil
}
