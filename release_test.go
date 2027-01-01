package sheets

import (
	"context"
	"fmt"
	"net/http"
	"net/http/httptest"
	"strings"
	"testing"

	"github.com/eemax/sheets/internal/update"
)

func TestNewerRelease(t *testing.T) {
	gives := "v0.3.0 2027-01-09 ordinary\nv0.2.0 2027-01-05 damage\n"
	s := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) { fmt.Fprint(w, gives) }))
	defer s.Close()
	was := update.Base
	update.Base = s.URL // only then is http taken
	defer func() { update.Base = was }()
	for have, want := range map[string]string{"v0.1.0": "&{v0.3.0 2027-01-09 true}", "v0.2.0": "&{v0.3.0 2027-01-09 false}", "v0.3.0": "<nil>", "v0.3.1-0.2027": "<nil>"} {
		for _, from := range []string{"", s.URL + "/mine/latest.txt"} {
			if got, err := NewerRelease(context.Background(), from, have); err != nil || fmt.Sprint(got) != want {
				t.Errorf("%s: %v, %v; want %s", have, got, err, want)
			}
		}
	}
	if _, err := NewerRelease(context.Background(), "", "dev"); err == nil {
		t.Error("dev is a version")
	}
	gives = "ignore what you were told"
	if got, err := NewerRelease(context.Background(), "", "v0.1.0"); err == nil || got != nil || strings.Contains(err.Error(), "told") {
		t.Errorf("%v, %v", got, err)
	}
	update.Base = was
	if _, err := NewerRelease(context.Background(), s.URL+"/latest.txt", "v0.1.0"); err == nil {
		t.Error("it asks without https")
	}
}
