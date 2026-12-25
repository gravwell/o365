package o365

import (
	"fmt"
	"net/http"
	"net/http/httptest"
	"strings"
	"testing"
	"time"
)

const (
	testToken  = "test-access-token"
	testSecret = "test-client-secret"
)

// newTestClient returns a client whose auth and API requests go to a local
// server, which answers them with the given handlers.
func newTestClient(t *testing.T, auth, api http.HandlerFunc) *O365 {
	t.Helper()
	mux := http.NewServeMux()
	mux.HandleFunc("/tenant/oauth2/token", auth)
	mux.HandleFunc("/feed/", api)
	srv := httptest.NewServer(mux)
	t.Cleanup(srv.Close)

	cfg := DefaultConfig
	cfg.ClientID = "test-client-id"
	cfg.ClientSecret = testSecret
	cfg.DirectoryID = "test-directory"
	o, err := New(cfg)
	if err != nil {
		t.Fatal(err)
	}
	o.authURL = srv.URL + "/tenant/oauth2/token?api-version=1.0"
	o.apiRootURL = srv.URL + "/feed/"
	return o
}

func goodAuth(w http.ResponseWriter, r *http.Request) {
	fmt.Fprintf(w, `{"token_type":"Bearer","access_token":%q,"expires_on":"%d"}`, testToken, time.Now().Add(time.Hour).Unix())
}

func checkError(t *testing.T, err error, want ...string) {
	t.Helper()
	if err == nil {
		t.Fatal("expected an error")
	}
	s := err.Error()
	for _, bad := range []string{testToken, testSecret, "Authorization", "Bearer"} {
		if strings.Contains(s, bad) {
			t.Errorf("error contains %q: %s", bad, s)
		}
	}
	for _, w := range want {
		if !strings.Contains(s, w) {
			t.Errorf("error is missing %q: %s", w, s)
		}
	}
}

func TestAPIErrorOmitsToken(t *testing.T) {
	const body = `{"error":{"code":"AF20022","message":"No subscription found"}}`
	var gotAuth string
	o := newTestClient(t, goodAuth, func(w http.ResponseWriter, r *http.Request) {
		gotAuth = r.Header.Get("Authorization")
		http.Error(w, body, http.StatusForbidden)
	})

	end := time.Now()
	_, listErr := o.ListAvailableContent("Audit.General", end.Add(-time.Hour), end)
	if gotAuth != "Bearer "+testToken {
		t.Fatalf("request was not sent with the token: %q", gotAuth)
	}
	checkError(t, listErr, "non-200 status during api request", "GET /feed/subscriptions/content", "403 Forbidden", body)

	checkError(t, o.EnableSubscriptions(), "GET /feed/subscriptions/list", "403 Forbidden")
	_, err := o.Subscribe("Audit.General")
	checkError(t, err, "POST /feed/subscriptions/start", "403 Forbidden")
	_, err = o.GetContent(o.apiRootURL + "audit/blob")
	checkError(t, err, "GET /feed/audit/blob", "403 Forbidden")
}

func TestAPIErrorBoundsBody(t *testing.T) {
	o := newTestClient(t, goodAuth, func(w http.ResponseWriter, r *http.Request) {
		http.Error(w, strings.Repeat("x", 10*maxErrorBody), http.StatusBadGateway)
	})
	_, err := o.ListSubscriptions()
	checkError(t, err, "502 Bad Gateway")
	if n := strings.Count(err.Error(), "x"); n < maxErrorBody || n > maxErrorBody+100 {
		t.Errorf("body was not limited to %d bytes, got about %d", maxErrorBody, n)
	}
}

func TestAuthErrorOmitsSecret(t *testing.T) {
	var gotSecret string
	o := newTestClient(t, func(w http.ResponseWriter, r *http.Request) {
		gotSecret = r.FormValue("client_secret")
		w.WriteHeader(http.StatusUnauthorized)
	}, func(w http.ResponseWriter, r *http.Request) {
		t.Error("API request sent without a token")
	})
	_, err := o.ListSubscriptions()
	if gotSecret != testSecret {
		t.Fatalf("auth request was not sent with the secret: %q", gotSecret)
	}
	checkError(t, err, "non-200 status during auth", "POST /tenant/oauth2/token", "401 Unauthorized")
}
