package excel

import (
	"bytes"
	"context"
	"encoding/json"
	"errors"
	"fmt"
	"io"
	"net/http"
	"net/url"
	"os"
	"strconv"
	"strings"
	"sync"
	"sync/atomic"
	"time"

	"github.com/eemax/sheets/internal/grid"
)

const (
	folder = "sheets-oracle/oracle"
	// SecretEnv is the variable the app's secret comes in, from sec.
	SecretEnv = "MSGRAPH_CLIENT_SECRET"
)

// Graph asks Excel for the web, through Microsoft Graph's workbook API.
type Graph struct {
	Base   string // https://graph.microsoft.com/v1.0
	Login  string // the token's address
	Folder string
	// Timeout bounds one request: an upload of a few kilobytes was seen to
	// hang for a minute and more, and to work at once when made again.
	Timeout time.Duration
	Tries   int
	Wait    func(time.Duration) // time.Sleep, or a test's
	Calls   atomic.Int64        // the requests made

	user, client, secret string
	mu                   sync.Mutex
	token                string
	expires              time.Time
}

// NewGraph reads the app's secret from the environment, and the tenant it
// asks: ORACLE_TENANT, ORACLE_CLIENT (the app) and ORACLE_USER (whose
// OneDrive takes the uploads), which scripts/oracle.sh reads from a file
// outside this public repo.
func NewGraph() (*Graph, error) {
	for _, k := range []string{SecretEnv, "ORACLE_TENANT", "ORACLE_CLIENT", "ORACLE_USER"} {
		if os.Getenv(k) == "" {
			return nil, fmt.Errorf("%s is not set: run this through scripts/oracle.sh (docs/excel-oracle.md, Setting up)", k)
		}
	}
	g := &Graph{
		Base:    "https://graph.microsoft.com/v1.0",
		Login:   "https://login.microsoftonline.com/" + os.Getenv("ORACLE_TENANT") + "/oauth2/v2.0/token",
		Folder:  folder,
		Timeout: 25 * time.Second, Tries: 6, Wait: time.Sleep,
		user: os.Getenv("ORACLE_USER"), client: os.Getenv("ORACLE_CLIENT"), secret: os.Getenv(SecretEnv),
	}
	return g, nil
}

// GraphError is a request Graph refused.
type GraphError struct {
	Status  int
	Code    string
	Message string
}

func (e *GraphError) Error() string { return fmt.Sprintf("%d %s: %s", e.Status, e.Code, e.Message) }

// WillNotOpen tells whether Excel refused the file itself, as damaged or
// as holding what it cannot open, and gives its code.
func WillNotOpen(err error) (string, bool) {
	var e *GraphError
	if errors.As(err, &e) && e.Status == http.StatusNotImplemented {
		return e.Code, true
	}
	return "", false
}

func (g *Graph) auth() (string, error) {
	g.mu.Lock()
	defer g.mu.Unlock()
	if time.Now().Before(g.expires) {
		return g.token, nil
	}
	form := url.Values{"client_id": {g.client}, "client_secret": {g.secret}, "grant_type": {"client_credentials"}, "scope": {"https://graph.microsoft.com/.default"}}
	var last error
	for try := 0; try < g.Tries; try++ {
		if try > 0 {
			g.Wait(time.Duration(try) * 2 * time.Second)
		}
		ctx, cancel := context.WithTimeout(context.Background(), g.Timeout)
		req, _ := http.NewRequestWithContext(ctx, "POST", g.Login, strings.NewReader(form.Encode()))
		req.Header.Set("Content-Type", "application/x-www-form-urlencoded")
		res, err := http.DefaultClient.Do(req)
		if err != nil {
			cancel()
			last = errors.New("asking for a token: no answer") // the error could quote the request
			continue
		}
		var t struct {
			AccessToken string `json:"access_token"`
			ExpiresIn   int    `json:"expires_in"`
			Error       string `json:"error"`
		}
		err = json.NewDecoder(res.Body).Decode(&t)
		res.Body.Close()
		cancel()
		if err == nil && t.AccessToken != "" {
			g.token, g.expires = t.AccessToken, time.Now().Add(time.Duration(t.ExpiresIn-300)*time.Second)
			return g.token, nil
		}
		last = fmt.Errorf("Microsoft refused the app's sign-in (%d %s): is the secret in sec still valid, and the tenant paid for?", res.StatusCode, t.Error)
		if res.StatusCode < 500 && res.StatusCode != 429 {
			return "", last
		}
	}
	return "", last
}

// do makes one request, again when it hangs, when Graph is busy (429, 503,
// 504, waiting as long as Retry-After asks) and once more on other 5xx.
func (g *Graph) do(method, u, session, ctype string, body []byte, out any) error {
	var last error
	for try := 0; try < g.Tries; try++ {
		tok, err := g.auth()
		if err != nil {
			return err
		}
		ctx, cancel := context.WithTimeout(context.Background(), g.Timeout)
		req, err := http.NewRequestWithContext(ctx, method, u, bytes.NewReader(body))
		if err != nil {
			cancel()
			return err
		}
		req.Header.Set("Authorization", "Bearer "+tok)
		if ctype != "" {
			req.Header.Set("Content-Type", ctype)
		}
		if session != "" {
			req.Header.Set("workbook-session-id", session)
		}
		g.Calls.Add(1)
		res, err := http.DefaultClient.Do(req)
		var data []byte
		if err == nil {
			data, err = io.ReadAll(res.Body)
			res.Body.Close()
		}
		cancel()
		if err != nil {
			last = fmt.Errorf("%s: no answer in %s", method, g.Timeout)
			g.Wait(time.Second)
			continue
		}
		if res.StatusCode < 300 {
			if out == nil || len(data) == 0 {
				return nil
			}
			return json.Unmarshal(data, out)
		}
		var e struct {
			Error struct {
				Code    string `json:"code"`
				Message string `json:"message"`
			} `json:"error"`
		}
		json.Unmarshal(data, &e)
		ge := &GraphError{res.StatusCode, e.Error.Code, e.Error.Message}
		last = ge
		busy := ge.Status == 429 || ge.Status == 503 || ge.Status == 504 || ge.Status == 409 || ge.Status == 423
		if !busy && (ge.Status < 500 || ge.Status == 501 || try > 0) {
			return ge
		}
		wait := time.Duration(2<<try) * time.Second
		if n, err := strconv.Atoi(res.Header.Get("Retry-After")); err == nil {
			wait = time.Duration(n) * time.Second
		}
		g.Wait(min(wait, 2*time.Minute))
	}
	return last
}

// Reply is what Excel for the web answered about a workbook.
type Reply struct {
	Source Source
	Sheets []ReplySheet
}

// ReplySheet is a sheet's used range, its values as Excel shows them.
type ReplySheet struct {
	Name     string
	R1, C1   int
	Values   [][]Value
	Formulas [][]string // as Excel reads them; "" for a constant or a spill
}

// At gives a cell's value.
func (s *ReplySheet) At(row, col int) Value {
	r, c := row-s.R1, col-s.C1
	if r < 0 || c < 0 || r >= len(s.Values) || c >= len(s.Values[r]) {
		return Value{}
	}
	return s.Values[r][c]
}

// Size is how far the used range reaches.
func (s *ReplySheet) Size() [2]int {
	if len(s.Values) == 0 {
		return [2]int{}
	}
	return [2]int{s.R1 + len(s.Values) - 1, s.C1 + len(s.Values[0]) - 1}
}

// Sheet finds a sheet by name.
func (r *Reply) Sheet(name string) *ReplySheet {
	for i := range r.Sheets {
		if strings.EqualFold(r.Sheets[i].Name, name) {
			return &r.Sheets[i]
		}
	}
	return nil
}

const xlsxType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

func (g *Graph) userURL() string { return g.Base + "/users/" + url.PathEscape(g.user) + "/drive" }

// Session is a workbook open in Excel for the web, nothing of it saved.
type Session struct {
	g        *Graph
	item, id string
	Source   Source
}

// Open uploads a workbook and opens it in a session that saves nothing.
// Close it, always: that deletes the upload.
func (g *Graph) Open(name string, data []byte) (*Session, error) {
	var it struct {
		ID string `json:"id"`
	}
	if err := g.do("PUT", g.userURL()+"/root:/"+g.Folder+"/"+url.PathEscape(name)+":/content", "", xlsxType, data, &it); err != nil {
		return nil, fmt.Errorf("upload: %w", err)
	}
	s := &Session{g: g, item: g.userURL() + "/items/" + it.ID}
	var ses struct {
		ID string `json:"id"`
	}
	if err := g.do("POST", s.item+"/workbook/createSession", "", "application/json", []byte(`{"persistChanges":false}`), &ses); err != nil {
		s.Close()
		return nil, fmt.Errorf("open: %w", err)
	}
	s.id = ses.ID
	version, lang := sessionFacts(ses.ID)
	s.Source = Source{App: "Excel for the web, through Microsoft Graph", Version: version, Language: lang, Date: time.Now().Format("2006-01-02")}
	return s, nil
}

// sessionFacts reads Excel's build and language out of a session's id,
// whose fields are written as their length, a point and their text
// (N16.16.0.20813.42305, 5.en-US).
func sessionFacts(id string) (version, lang string) {
	version, lang = "version not given", "language not given"
	if _, s, ok := strings.Cut(id, ".N16."); ok && len(s) >= 16 {
		version = s[:16]
	}
	if _, s, ok := strings.Cut(id, "5.en-"); ok && len(s) >= 2 {
		lang = "en-" + s[:2]
	}
	return version, lang
}

// Close ends the session and deletes the upload (it goes to the recycle
// bin, which nothing here empties).
func (s *Session) Close() error {
	if s.id != "" {
		s.g.do("POST", s.item+"/workbook/closeSession", s.id, "application/json", []byte("{}"), nil)
	}
	return s.g.do("DELETE", s.item, "", "", nil, nil)
}

// Do makes a request on the open workbook: path is below /workbook/.
func (s *Session) Do(method, path string, body, out any) error {
	var b []byte
	if body != nil {
		b, _ = json.Marshal(body)
	}
	return s.g.do(method, s.item+"/workbook/"+path, s.id, "application/json", b, out)
}

// SheetPath is a sheet's address, for Do.
func SheetPath(name string) string {
	return "worksheets('" + url.PathEscape(strings.ReplaceAll(name, "'", "''")) + "')"
}

// chunk is how many cells one request reads.
const chunk = 20000

// Read calculates the whole workbook and reads each sheet's used range.
func (s *Session) Read() (*Reply, error) {
	if err := s.Do("POST", "application/calculate", map[string]string{"calculationType": "Full"}, nil); err != nil {
		return nil, fmt.Errorf("calculate: %w", err)
	}
	r := &Reply{Source: s.Source}
	var ws struct {
		Value []struct {
			Name string `json:"name"`
		} `json:"value"`
	}
	if err := s.Do("GET", "worksheets?$select=name", nil, &ws); err != nil {
		return nil, fmt.Errorf("sheets: %w", err)
	}
	for _, w := range ws.Value {
		sh, err := s.used(w.Name)
		if err != nil {
			return nil, fmt.Errorf("reading %s: %w", w.Name, err)
		}
		r.Sheets = append(r.Sheets, *sh)
	}
	return r, nil
}

func (s *Session) used(name string) (*ReplySheet, error) {
	var u struct {
		Address string `json:"address"`
	}
	if err := s.Do("GET", SheetPath(name)+"/usedRange(valuesOnly=true)?$select=address", nil, &u); err != nil {
		return nil, err
	}
	rg, err := grid.ParseRange(u.Address[strings.LastIndex(u.Address, "!")+1:])
	if err != nil {
		return nil, err
	}
	sh := &ReplySheet{Name: name, R1: rg.R1, C1: rg.C1}
	step := max(1, chunk/rg.Cols())
	for r := rg.R1; r <= rg.R2; r += step {
		part := grid.Range{R1: r, C1: rg.C1, R2: min(r+step-1, rg.R2), C2: rg.C2}
		vals, forms, err := s.Range(name, part)
		if err != nil {
			return nil, err
		}
		sh.Values, sh.Formulas = append(sh.Values, vals...), append(sh.Formulas, forms...)
	}
	return sh, nil
}

// Range reads the values and formulas of some cells.
func (s *Session) Range(sheet string, rg grid.Range) ([][]Value, [][]string, error) {
	var x struct {
		Values   [][]any    `json:"values"`
		Types    [][]string `json:"valueTypes"`
		Formulas [][]any    `json:"formulas"`
	}
	addr := grid.CellName(rg.R1, rg.C1) + ":" + grid.CellName(rg.R2, rg.C2)
	if err := s.Do("GET", SheetPath(sheet)+"/range(address='"+addr+"')?$select=values,valueTypes,formulas", nil, &x); err != nil {
		return nil, nil, err
	}
	vals, forms := make([][]Value, len(x.Values)), make([][]string, len(x.Values))
	for i, row := range x.Values {
		for j, v := range row {
			vals[i] = append(vals[i], graphValue(v, x.Types[i][j]))
			f, _ := x.Formulas[i][j].(string)
			if !strings.HasPrefix(f, "=") || f == v {
				f = ""
			}
			forms[i] = append(forms[i], strings.TrimPrefix(f, "="))
		}
	}
	return vals, forms, nil
}

func graphValue(v any, kind string) Value {
	switch x := v.(type) {
	case float64:
		return Num(x)
	case bool:
		return Boolean(x)
	case string:
		switch kind {
		case "Empty":
			return Value{}
		case "Error":
			return Err(x)
		}
		return Str(x)
	}
	return Value{}
}

// Ask opens a workbook, reads all of it, and leaves nothing behind.
func (g *Graph) Ask(name string, data []byte) (*Reply, error) {
	s, err := g.Open(name, data)
	if err != nil {
		return nil, err
	}
	r, err := s.Read()
	if cerr := s.Close(); err == nil && cerr != nil {
		return r, fmt.Errorf("answered, but its upload could not be deleted: %w", cerr)
	}
	return r, err
}

// Clean deletes uploads a stopped run left in the folder, and says how many.
func (g *Graph) Clean() (int, error) {
	var l struct {
		Value []struct {
			ID   string `json:"id"`
			Name string `json:"name"`
		} `json:"value"`
	}
	if err := g.do("GET", g.userURL()+"/root:/"+g.Folder+":/children?$select=id,name&$top=200", "", "", nil, &l); err != nil {
		return 0, err
	}
	for i, it := range l.Value {
		if err := g.do("DELETE", g.userURL()+"/items/"+it.ID, "", "", nil, nil); err != nil {
			return i, err
		}
	}
	return len(l.Value), nil
}
