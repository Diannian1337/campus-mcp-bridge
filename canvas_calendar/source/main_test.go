package main

import (
	"encoding/json"
	"net/http"
	"net/http/httptest"
	"strings"
	"testing"
	"time"
)

const sampleICS = `BEGIN:VCALENDAR
VERSION:2.0
X-WR-CALNAME:Student Campus Calendar
BEGIN:VEVENT
DTSTART;VALUE=DATE:20261110
UID:event-assignment-2831782
SUMMARY:Homework 4: Graph Algorithms [CS_3114_12345_202609]
DESCRIPTION:Implement Dijkstra's algorithm\nand submit via Canvas.
URL:https://canvas.university.edu/calendar?include_contexts=course_99123#assignment_2831782
END:VEVENT
BEGIN:VEVENT
DTSTART:20261112T180000Z
DTEND:20261112T193000Z
UID:event-calendar-event-44100
SUMMARY:Midterm Review Session [MATH-201-Fall2026]
LOCATION:Science Hall 100
X-ALT-DESC;FMTTYPE=text/html:<p>Bring <b>practice</b> exam.</p><script>bad()</script>
URL:https://canvas.university.edu/calendar?include_contexts=course_88210#calendar_event_44100
END:VEVENT
END:VCALENDAR
`

func TestFriendlyCourseAndBestLink(t *testing.T) {
	if got := friendlyCourse("CS_3114_12345_202609"); got != "CS 3114" {
		t.Fatalf("friendlyCourse = %q, want %q", got, "CS 3114")
	}
	if got := friendlyCourse("MATH-201-Fall2026"); got != "MATH 201" {
		t.Fatalf("friendlyCourse = %q, want %q", got, "MATH 201")
	}
	wantURL := "https://canvas.university.edu/courses/99123/assignments/2831782"
	gotURL := bestLink("https://canvas.university.edu/calendar?include_contexts=course_99123#assignment_2831782")
	if gotURL != wantURL {
		t.Fatalf("bestLink = %q, want %q", gotURL, wantURL)
	}
}

func TestParseICSAndMCPTools(t *testing.T) {
	t.Setenv("CANVAS_CAL_NOW", "2026-11-08T12:00:00Z")
	srv := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
		w.Header().Set("Content-Type", "text/calendar")
		_, _ = w.Write([]byte(sampleICS))
	}))
	defer srv.Close()

	loc, err := time.LoadLocation("UTC")
	if err != nil {
		t.Fatal(err)
	}
	feed := &Feed{
		cfg:    Config{FeedURL: srv.URL, Timezone: "UTC"},
		loc:    loc,
		client: srv.Client(),
	}

	var got rpcResp
	send := func(r rpcResp) { got = r }

	handle(feed, []byte(`{"jsonrpc":"2.0","id":1,"method":"initialize","params":{"protocolVersion":"2025-06-18"}}`), send)
	if got.Error != nil {
		t.Fatalf("initialize error: %+v", got.Error)
	}

	handle(feed, []byte(`{"jsonrpc":"2.0","id":2,"method":"tools/list","params":{}}`), send)
	if got.Error != nil {
		t.Fatalf("tools/list error: %+v", got.Error)
	}

	handle(feed, []byte(`{"jsonrpc":"2.0","id":3,"method":"resources/list","params":{}}`), send)
	if got.Error != nil {
		t.Fatalf("resources/list error: %+v", got.Error)
	}

	up, err := feed.toolUpcoming(Args{"days": float64(7)})
	if err != nil {
		t.Fatalf("toolUpcoming error: %v", err)
	}
	if !strings.Contains(up, "CS 3114") || !strings.Contains(up, "Homework 4: Graph Algorithms") {
		t.Fatalf("unexpected upcoming output: %s", up)
	}

	searchJSON, err := feed.toolConnectorSearch(Args{"query": "practice"})
	if err != nil {
		t.Fatalf("toolConnectorSearch error: %v", err)
	}
	var sr struct {
		Results []struct {
			ID    string `json:"id"`
			Title string `json:"title"`
			URL   string `json:"url"`
		} `json:"results"`
	}
	if err := json.Unmarshal([]byte(searchJSON), &sr); err != nil {
		t.Fatalf("invalid search JSON: %v", err)
	}
	if len(sr.Results) != 1 || sr.Results[0].ID != "event-calendar-event-44100" {
		t.Fatalf("unexpected search results: %+v", sr.Results)
	}

	fetchJSON, err := feed.toolConnectorFetch(Args{"id": "event-calendar-event-44100"})
	if err != nil {
		t.Fatalf("toolConnectorFetch error: %v", err)
	}
	if !strings.Contains(fetchJSON, "Bring practice exam.") || strings.Contains(fetchJSON, "bad()") {
		t.Fatalf("unexpected fetch output: %s", fetchJSON)
	}
}
