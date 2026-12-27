package testwork

import "testing"

func TestRotation(t *testing.T) {
	for _, n := range []int{1, 3, cycle - 1, cycle, cycle + 1, 147} {
		commands := make([][]string, n)
		for i := range commands {
			commands[i] = []string{"set"}
		}
		commands[n-1] = []string{"set", "chart add"}
		seen := make([]bool, n)
		for s := 7; s < 7+cycle; s++ {
			selected := cover(s, commands)
			if !selected[n-1] {
				t.Fatal("lost the only chart command")
			}
			any := false
			for i := range commands {
				if take(s, i, n) {
					any = true
					seen[i] = true
					if !selected[i] || !take(s+cycle, i, n) {
						t.Fatalf("seed %d case %d of %d", s, i, n)
					}
				}
			}
			if !any {
				t.Fatalf("empty at %d of %d", s, n)
			}
		}
		for i, b := range seen {
			if !b || !take(-1, i, n) {
				t.Fatalf("lost %d of %d", i, n)
			}
		}
	}
}
