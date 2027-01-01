package update

import (
	"context"
	"errors"
	"fmt"
	"io"
	"net/http"
	"net/url"
	"strings"
	"time"
)

// Base is where the releases are. Nothing a person, a file or the environment says changes
// it: tests do, and a build for trying it out (-ldflags "-X …/internal/update.Base=…").
var Base = "https://github.com/eemax/sheets"

// fileURL is where the latest release has its file; GitHub leads from there to it.
func fileURL() string { return Base + "/releases/latest/download/" + FileName }

// partURL is where a release has one of its files.
func partURL(v Version, name string) string {
	return Base + "/releases/download/" + v.String() + "/" + name
}

// Unseen says why nothing was learned. Its words are all built in: what a server says is not
// passed on.
type Unseen struct{ why string }

func (u *Unseen) Error() string { return u.why }

var (
	errRedirect = &Unseen{"it led to another place than the releases are kept in"}
	errFile     = &Unseen{"what it gave is not the file that names a version"}
	errTooLong  = &Unseen{"what it gave is larger than it may be"}
)

// allowed tells where a request that began at from may be led: nowhere but on the same host,
// and from GitHub to where it keeps the files of releases.
func allowed(from, to *url.URL) bool {
	if to.Scheme != from.Scheme || to.User != nil {
		return false
	}
	return to.Host == from.Host || from.Host == "github.com" && strings.HasSuffix(to.Host, ".githubusercontent.com")
}

// get asks for a file, plainly: no account, no cookies, no word of who or what asks beyond
// the name of the program. idle is how long the answer may stand still.
func get(ctx context.Context, from string, idle time.Duration) (io.ReadCloser, error) {
	ctx, stop := context.WithCancel(ctx)
	still := time.AfterFunc(idle, stop)
	end := func() { still.Stop(); stop() }
	req, err := http.NewRequestWithContext(ctx, http.MethodGet, from, nil)
	if err != nil || req.URL.Scheme != "https" && !strings.HasPrefix(Base, "http://") {
		end()
		return nil, &Unseen{"it is no address to ask"}
	}
	req.Header.Set("User-Agent", "sheets")
	client := &http.Client{
		Transport: &http.Transport{Proxy: http.ProxyFromEnvironment, DisableKeepAlives: true, DisableCompression: true,
			ForceAttemptHTTP2: true, MaxResponseHeaderBytes: 64 << 10},
		CheckRedirect: func(r *http.Request, via []*http.Request) error {
			if len(via) > 5 || !allowed(req.URL, r.URL) {
				return errRedirect
			}
			r.Header.Del("Referer")
			return nil
		},
	}
	resp, err := client.Do(req)
	if err != nil {
		late := ctx.Err() != nil
		end()
		if errors.Is(err, errRedirect) {
			return nil, errRedirect
		}
		if late {
			return nil, &Unseen{"no answer came in time"}
		}
		return nil, &Unseen{"no connection could be made"}
	}
	if resp.StatusCode != http.StatusOK {
		resp.Body.Close()
		end()
		if resp.StatusCode == http.StatusNotFound {
			return nil, &Unseen{"the release has no such file (404)"}
		}
		return nil, &Unseen{fmt.Sprintf("the answer was %d", resp.StatusCode)}
	}
	return &body{resp.Body, still, idle, end}, nil
}

// body is an answer that ends when it stands still.
type body struct {
	io.ReadCloser
	still *time.Timer
	idle  time.Duration
	end   func()
}

func (b *body) Read(p []byte) (int, error) {
	n, err := b.ReadCloser.Read(p)
	if n > 0 {
		b.still.Reset(b.idle)
	}
	return n, err
}

func (b *body) Close() error {
	defer b.end()
	return b.ReadCloser.Close()
}

// small reads a file of at most so many bytes, whole.
func small(ctx context.Context, from string, most int64) ([]byte, error) {
	r, err := get(ctx, from, time.Minute)
	if err != nil {
		return nil, err
	}
	defer r.Close()
	data, err := io.ReadAll(io.LimitReader(r, most+1))
	switch {
	case int64(len(data)) > most:
		return nil, errTooLong
	case err != nil && ctx.Err() != nil:
		return nil, &Unseen{"no answer came in time"}
	case err != nil:
		return nil, &Unseen{"the answer broke off"}
	}
	return data, nil
}

// Read asks for the file that names the latest version: at from, or where sheets has its own
// for "".
func Read(ctx context.Context, from string) (Latest, error) {
	if from == "" {
		from = fileURL()
	}
	data, err := small(ctx, from, fileMost)
	if err != nil {
		return Latest{}, err
	}
	l, ok := ParseFile(data)
	if !ok {
		return Latest{}, errFile
	}
	return l, nil
}
