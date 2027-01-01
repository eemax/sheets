package xlsxtest

import (
	"net/http"
	"os"
	"testing"
)

// However a machine is set up to reach the network, no test does. A server of a test's own, on
// this machine, is reached.
func TestOwnCacheHasNoNetwork(t *testing.T) {
	for _, name := range []string{"SHEETS_CACHE_DIR", "SHEETS_UPDATE", "HTTP_PROXY", "HTTPS_PROXY", "http_proxy", "https_proxy"} {
		t.Setenv(name, os.Getenv(name))
	}
	t.Setenv("NO_PROXY", "*")
	t.Setenv("no_proxy", "github.com")
	OwnCache(func() int {
		for to, want := range map[string]string{"https://github.com/x": "http://127.0.0.1:1", "http://github.com/x": "http://127.0.0.1:1", "http://127.0.0.1:5/x": ""} {
			r, _ := http.NewRequest("GET", to, nil)
			by, err := http.ProxyFromEnvironment(r)
			got := ""
			if by != nil {
				got = by.String()
			}
			if err != nil || got != want {
				t.Errorf("%s is asked by %q, %v", to, got, err)
			}
		}
		return 0
	})
}
