// canvas-calendar: read-only MCP server + CLI for a Canvas LMS calendar feed (.ics).
//
// Runs as a stdio MCP server by default (compatible with Claude and ChatGPT custom
// MCP connectors via mcp-auth-proxy as well as local stdio clients), or as a
// command-line tool: upcoming | search | event | courses.
// Standard library only, compiling to a single static binary per platform.
package main

import (
	"bufio"
	"bytes"
	"crypto/sha256"
	"encoding/hex"
	"encoding/json"
	"errors"
	"flag"
	"fmt"
	"html"
	"io"
	"net/http"
	"net/url"
	"os"
	"path/filepath"
	"regexp"
	"sort"
	"strconv"
	"strings"
	"sync"
	"time"
	"unicode/utf8"

	_ "time/tzdata" // Windows lacks a built-in zoneinfo database; embed it.
)

const (
	appName    = "canvas-calendar"
	appVersion = "0.2.0"
	cacheTTL   = 5 * time.Minute
	retryGap   = time.Minute
	defaultTZ  = "America/New_York"
	noURLMsg   = "Canvas calendar feed URL is not configured yet: set feed_url in config.json (Canvas -> Calendar -> Calendar Feed at the bottom of the right sidebar), or set CANVAS_ICS_URL."
)

// ---------------------------------------------------------------- config

type Config struct {
	FeedURL  string `json:"feed_url"`
	Timezone string `json:"timezone"`
}

func exeDir() string {
	p, err := os.Executable()
	if err != nil {
		return "."
	}
	if r, err := filepath.EvalSymlinks(p); err == nil {
		p = r
	}
	return filepath.Dir(p)
}

// loadConfig resolves settings: --feed > CANVAS_ICS_URL > config file
// (--config, then <exe>/../config.json, then <exe>/config.json).
func loadConfig(configPath, feedFlag string) (Config, error) {
	var cfg Config
	var firstErr error
	d := exeDir()
	candidates := []string{}
	if configPath != "" {
		candidates = append(candidates, configPath)
	}
	candidates = append(candidates, filepath.Join(d, "..", "config.json"), filepath.Join(d, "config.json"))
	for _, c := range candidates {
		b, err := os.ReadFile(c)
		if err != nil {
			if c == configPath && firstErr == nil {
				firstErr = fmt.Errorf("unable to read config file %s", filepath.Base(c))
			}
			continue
		}
		b = bytes.TrimPrefix(b, []byte("\xef\xbb\xbf")) // tolerate a UTF-8 BOM from Windows editors
		if err := json.Unmarshal(b, &cfg); err != nil {
			return cfg, fmt.Errorf("config file %s is not valid JSON: %v", filepath.Base(c), err)
		}
		firstErr = nil
		break
	}
	if v := strings.TrimSpace(os.Getenv("CANVAS_ICS_URL")); v != "" {
		cfg.FeedURL = v
	}
	if feedFlag != "" {
		cfg.FeedURL = feedFlag
	}
	cfg.FeedURL = strings.TrimSpace(cfg.FeedURL)
	if cfg.Timezone == "" {
		cfg.Timezone = defaultTZ
	}
	if cfg.FeedURL == "" {
		if firstErr != nil {
			return cfg, fmt.Errorf("%v; %s", firstErr, noURLMsg)
		}
		return cfg, errors.New(noURLMsg)
	}
	if u, err := url.Parse(cfg.FeedURL); err != nil || u.Scheme != "https" || u.Host == "" {
		return cfg, errors.New("feed_url must be an https:// Canvas calendar feed URL")
	}
	return cfg, nil
}

// ---------------------------------------------------------------- model

type Event struct {
	UID         string
	Kind        string // assignment | event | other
	Title       string
	CourseTag   string
	Course      string
	AllDay      bool
	Start       time.Time
	End         time.Time
	SortKey     time.Time // when it is due / starts
	Until       time.Time // after this moment it is in the past
	Description string
	Location    string
	Link        string
}

type Calendar struct {
	Name   string
	Events []Event
}

// ---------------------------------------------------------------- ICS parsing

var (
	reCourseTag  = regexp.MustCompile(`\s*\[([^\[\]]+)\]\s*$`)
	reCourseCode = regexp.MustCompile(`^([A-Za-z]{2,6})[_-](\d{3,4}[A-Za-z]?)(?:[_-].*)?$`)
	reAssignFrag = regexp.MustCompile(`^assignment_(\d+)$`)
	reCourseCtx  = regexp.MustCompile(`course_(\d+)`)
	reScript     = regexp.MustCompile(`(?is)<(script|style)[^>]*>.*?</(script|style)>`)
	reLinkTag    = regexp.MustCompile(`(?is)<link[^>]*>`)
	reBlockEnd   = regexp.MustCompile(`(?i)<br\s*/?>|</p>|</li>|</div>|</h[1-6]>|</tr>`)
	reTag        = regexp.MustCompile(`(?s)<[^>]+>`)
	reManyNL     = regexp.MustCompile(`\n{3,}`)
)

type prop struct {
	params map[string]string
	value  string
}

// unfold joins RFC 5545 folded lines (continuations start with a space or tab).
func unfold(data string) []string {
	data = strings.ReplaceAll(data, "\r\n", "\n")
	data = strings.ReplaceAll(data, "\r", "\n")
	var out []string
	for _, l := range strings.Split(data, "\n") {
		if len(l) > 0 && (l[0] == ' ' || l[0] == '\t') && len(out) > 0 {
			out[len(out)-1] += l[1:]
		} else {
			out = append(out, l)
		}
	}
	return out
}

func splitProp(line string) (string, map[string]string, string) {
	inQuote := false
	idx := -1
	for i := 0; i < len(line); i++ {
		if line[i] == '"' {
			inQuote = !inQuote
		} else if line[i] == ':' && !inQuote {
			idx = i
			break
		}
	}
	if idx < 0 {
		return strings.ToUpper(line), nil, ""
	}
	parts := strings.Split(line[:idx], ";")
	params := map[string]string{}
	for _, p := range parts[1:] {
		if k, v, ok := strings.Cut(p, "="); ok {
			params[strings.ToUpper(k)] = strings.Trim(v, `"`)
		}
	}
	return strings.ToUpper(parts[0]), params, line[idx+1:]
}

func unescapeText(s string) string {
	if !strings.Contains(s, `\`) {
		return s
	}
	var b strings.Builder
	for i := 0; i < len(s); i++ {
		if s[i] == '\\' && i+1 < len(s) {
			switch s[i+1] {
			case 'n', 'N':
				b.WriteByte('\n')
			case ',', ';', '\\', ':':
				b.WriteByte(s[i+1])
			default:
				b.WriteByte('\\')
				b.WriteByte(s[i+1])
			}
			i++
			continue
		}
		b.WriteByte(s[i])
	}
	return b.String()
}

func parseDT(value string, params map[string]string, loc *time.Location) (time.Time, bool, error) {
	value = strings.TrimSpace(value)
	if params["VALUE"] == "DATE" || len(value) == 8 {
		if len(value) > 8 {
			value = value[:8]
		}
		t, err := time.ParseInLocation("20060102", value, loc)
		return t, true, err
	}
	if strings.HasSuffix(value, "Z") {
		t, err := time.Parse("20060102T150405Z", value)
		return t.In(loc), false, err
	}
	l := loc
	if tz := params["TZID"]; tz != "" {
		if ll, err := time.LoadLocation(tz); err == nil {
			l = ll
		}
	}
	t, err := time.ParseInLocation("20060102T150405", value, l)
	return t.In(loc), false, err
}

func parseICS(data string, loc *time.Location) (Calendar, error) {
	var cal Calendar
	if !strings.Contains(data, "BEGIN:VCALENDAR") {
		return cal, errors.New("response is not a valid iCalendar feed (your feed URL may have expired; copy a fresh Calendar Feed link from Canvas)")
	}
	var cur map[string]prop
	nested := 0
	for _, line := range unfold(data) {
		if line == "" {
			continue
		}
		name, params, value := splitProp(line)
		switch {
		case name == "BEGIN" && strings.EqualFold(value, "VEVENT") && cur == nil:
			cur, nested = map[string]prop{}, 0
			continue
		case name == "END" && strings.EqualFold(value, "VEVENT") && cur != nil && nested == 0:
			if ev, ok := buildEvent(cur, loc); ok {
				cal.Events = append(cal.Events, ev)
			}
			cur = nil
			continue
		case name == "BEGIN" && cur != nil:
			nested++
			continue
		case name == "END" && cur != nil:
			if nested > 0 {
				nested--
			}
			continue
		}
		if cur != nil {
			if _, seen := cur[name]; !seen && nested == 0 {
				cur[name] = prop{params, value}
			}
		} else if name == "X-WR-CALNAME" {
			cal.Name = unescapeText(value)
		}
	}
	sort.SliceStable(cal.Events, func(i, j int) bool { return cal.Events[i].SortKey.Before(cal.Events[j].SortKey) })
	return cal, nil
}

func buildEvent(p map[string]prop, loc *time.Location) (Event, bool) {
	ds, ok := p["DTSTART"]
	if !ok {
		return Event{}, false
	}
	start, allDay, err := parseDT(ds.value, ds.params, loc)
	if err != nil {
		return Event{}, false
	}
	ev := Event{UID: strings.TrimSpace(p["UID"].value), Start: start, AllDay: allDay}
	if de, ok := p["DTEND"]; ok {
		if t, _, err := parseDT(de.value, de.params, loc); err == nil {
			ev.End = t
		}
	}

	summary := strings.TrimSpace(unescapeText(p["SUMMARY"].value))
	if m := reCourseTag.FindStringSubmatchIndex(summary); m != nil {
		ev.CourseTag = strings.TrimSpace(summary[m[2]:m[3]])
		summary = strings.TrimSpace(summary[:m[0]])
	}
	ev.Title = summary
	ev.Course = friendlyCourse(ev.CourseTag)

	uid := strings.ToLower(ev.UID)
	switch {
	case strings.Contains(uid, "assignment"):
		ev.Kind = "assignment"
	case strings.Contains(uid, "calendar-event") || strings.Contains(uid, "calendar_event"):
		ev.Kind = "event"
	default:
		ev.Kind = "other"
	}

	desc := strings.TrimSpace(unescapeText(p["DESCRIPTION"].value))
	if desc == "" {
		desc = htmlToText(unescapeText(p["X-ALT-DESC"].value))
	}
	ev.Description = cleanText(desc)
	ev.Location = strings.TrimSpace(unescapeText(p["LOCATION"].value))
	ev.Link = bestLink(strings.TrimSpace(p["URL"].value))

	if allDay {
		endOfDay := time.Date(start.Year(), start.Month(), start.Day(), 23, 59, 59, 0, loc)
		ev.SortKey = start
		if ev.Kind == "assignment" {
			ev.SortKey = endOfDay
		}
		ev.Until = endOfDay
		if !ev.End.IsZero() && ev.End.Sub(start) > 24*time.Hour { // multi-day; DTEND is exclusive
			ev.Until = ev.End.Add(-time.Second)
		}
	} else {
		ev.SortKey, ev.Until = start, start
		if ev.End.After(start) {
			ev.Until = ev.End
		}
	}
	return ev, true
}

func friendlyCourse(tag string) string {
	if m := reCourseCode.FindStringSubmatch(tag); m != nil {
		return strings.ToUpper(m[1]) + " " + m[2]
	}
	return tag
}

// bestLink turns Canvas's calendar URL into a direct assignment link when possible.
func bestLink(raw string) string {
	if raw == "" {
		return ""
	}
	u, err := url.Parse(raw)
	if err != nil || u.Host == "" {
		return raw
	}
	if m := reAssignFrag.FindStringSubmatch(u.Fragment); m != nil {
		if c := reCourseCtx.FindStringSubmatch(u.Query().Get("include_contexts")); c != nil {
			return fmt.Sprintf("%s://%s/courses/%s/assignments/%s", u.Scheme, u.Host, c[1], m[1])
		}
	}
	return raw
}

func htmlToText(s string) string {
	if s == "" {
		return ""
	}
	s = reScript.ReplaceAllString(s, "")
	s = reLinkTag.ReplaceAllString(s, "")
	s = reBlockEnd.ReplaceAllString(s, "\n")
	s = reTag.ReplaceAllString(s, "")
	return html.UnescapeString(s)
}

func cleanText(s string) string {
	s = strings.ReplaceAll(s, "\u00a0", " ")
	s = strings.ReplaceAll(s, "\r", "")
	lines := strings.Split(s, "\n")
	for i, l := range lines {
		lines[i] = strings.TrimRight(l, " \t")
	}
	s = reManyNL.ReplaceAllString(strings.Join(lines, "\n"), "\n\n")
	return strings.TrimSpace(s)
}

// ---------------------------------------------------------------- feed + cache

type Snapshot struct {
	Cal       *Calendar
	FetchedAt time.Time
	Stale     bool
	StaleWhy  string
}

type Feed struct {
	mu          sync.Mutex
	cfg         Config
	cfgErr      error
	loc         *time.Location
	client      *http.Client
	snap        Snapshot
	lastAttempt time.Time
}

func newFeed(cfg Config, cfgErr error) *Feed {
	loc, err := time.LoadLocation(cfg.Timezone)
	if err != nil {
		loc, _ = time.LoadLocation(defaultTZ)
		cfg.Timezone = defaultTZ
	}
	return &Feed{cfg: cfg, cfgErr: cfgErr, loc: loc, client: &http.Client{Timeout: 25 * time.Second}}
}

func (f *Feed) redact(s string) string {
	if f.cfg.FeedURL != "" {
		s = strings.ReplaceAll(s, f.cfg.FeedURL, "<calendar-feed-url>")
	}
	return s
}

func (f *Feed) cachePath() string {
	d, err := os.UserCacheDir()
	if err != nil {
		d = os.TempDir()
	}
	h := sha256.Sum256([]byte(f.cfg.FeedURL))
	return filepath.Join(d, appName, "feed-"+hex.EncodeToString(h[:6])+".ics")
}

func (f *Feed) download() (string, error) {
	req, err := http.NewRequest("GET", f.cfg.FeedURL, nil)
	if err != nil {
		return "", errors.New("invalid calendar feed URL format")
	}
	req.Header.Set("User-Agent", appName+"/"+appVersion)
	req.Header.Set("Accept", "text/calendar, */*")
	resp, err := f.client.Do(req)
	if err != nil {
		return "", fmt.Errorf("failed to fetch Canvas calendar: %s", f.redact(err.Error()))
	}
	defer resp.Body.Close()
	if resp.StatusCode != http.StatusOK {
		hint := ""
		if resp.StatusCode == 400 || resp.StatusCode == 401 || resp.StatusCode == 403 || resp.StatusCode == 404 {
			hint = " (your feed URL may have expired; copy a fresh Calendar Feed link from Canvas)"
		}
		return "", fmt.Errorf("Canvas returned HTTP %d%s", resp.StatusCode, hint)
	}
	b, err := io.ReadAll(io.LimitReader(resp.Body, 20<<20))
	if err != nil {
		return "", fmt.Errorf("failed to read calendar payload: %s", f.redact(err.Error()))
	}
	return string(b), nil
}

// get returns the calendar, refreshing at most every cacheTTL. If a refresh
// fails it falls back to the last good copy (in memory, then on disk).
func (f *Feed) get() (Snapshot, error) {
	f.mu.Lock()
	defer f.mu.Unlock()
	if f.cfgErr != nil {
		return Snapshot{}, f.cfgErr
	}
	if f.snap.Cal != nil && !f.snap.Stale && time.Since(f.snap.FetchedAt) < cacheTTL {
		return f.snap, nil
	}
	if f.snap.Cal != nil && f.snap.Stale && time.Since(f.lastAttempt) < retryGap {
		return f.snap, nil
	}
	f.lastAttempt = time.Now()
	body, err := f.download()
	if err == nil {
		cal, perr := parseICS(body, f.loc)
		if perr == nil {
			f.snap = Snapshot{Cal: &cal, FetchedAt: time.Now()}
			p := f.cachePath()
			if os.MkdirAll(filepath.Dir(p), 0o700) == nil {
				_ = os.WriteFile(p, []byte(body), 0o600)
			}
			return f.snap, nil
		}
		err = perr
	}
	if f.snap.Cal != nil {
		f.snap.Stale, f.snap.StaleWhy = true, err.Error()
		return f.snap, nil
	}
	p := f.cachePath()
	if b, rerr := os.ReadFile(p); rerr == nil {
		if cal, perr := parseICS(string(b), f.loc); perr == nil {
			fetched := time.Now()
			if st, serr := os.Stat(p); serr == nil {
				fetched = st.ModTime()
			}
			f.snap = Snapshot{Cal: &cal, FetchedAt: fetched, Stale: true, StaleWhy: err.Error()}
			return f.snap, nil
		}
	}
	return Snapshot{}, err
}

func (f *Feed) now() time.Time {
	if v := os.Getenv("CANVAS_CAL_NOW"); v != "" { // for testing
		if t, err := time.Parse(time.RFC3339, v); err == nil {
			return t.In(f.loc)
		}
	}
	return time.Now().In(f.loc)
}

// ---------------------------------------------------------------- formatting

var weekdayShort = [...]string{"Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"}

func fmtDate(t time.Time) string { return t.Format("2006-01-02") + " " + weekdayShort[t.Weekday()] }

func sameDay(a, b time.Time) bool {
	return a.Year() == b.Year() && a.YearDay() == b.YearDay()
}

func dayDiff(from, to time.Time) int {
	a := time.Date(from.Year(), from.Month(), from.Day(), 0, 0, 0, 0, time.UTC)
	b := time.Date(to.Year(), to.Month(), to.Day(), 0, 0, 0, 0, time.UTC)
	return int(b.Sub(a).Hours() / 24)
}

func kindLabel(k string) string {
	switch k {
	case "assignment":
		return "Assignment / Quiz"
	case "event":
		return "Event"
	}
	return "Other"
}

func whenText(e Event) string {
	if e.AllDay {
		if !e.End.IsZero() && e.End.Sub(e.Start) > 24*time.Hour {
			return fmtDate(e.Start) + " to " + fmtDate(e.End.Add(-24*time.Hour)) + " (all day)"
		}
		if e.Kind == "assignment" {
			return fmtDate(e.Start) + " all day (Canvas all-day assignments are typically due at 23:59 local time)"
		}
		return fmtDate(e.Start) + " (all day)"
	}
	s := fmtDate(e.Start) + " " + e.Start.Format("15:04")
	if e.End.After(e.Start) {
		if sameDay(e.Start, e.End) {
			s += "-" + e.End.Format("15:04")
		} else {
			s += " to " + fmtDate(e.End) + " " + e.End.Format("15:04")
		}
	}
	return s
}

func relative(e Event, now time.Time) string {
	if e.Until.Before(now) {
		if d := dayDiff(e.SortKey, now); d > 0 {
			return fmt.Sprintf("%d days ago", d)
		}
		return "earlier today"
	}
	if !e.AllDay && !e.Start.After(now) {
		return "in progress"
	}
	switch d := dayDiff(now, e.SortKey); {
	case d <= 0:
		if e.AllDay {
			return "today"
		}
		left := e.SortKey.Sub(now)
		if left < time.Hour {
			return fmt.Sprintf("today, %d min left", int(left.Minutes()))
		}
		return fmt.Sprintf("today, ~%d hr left", int(left.Hours()))
	case d == 1:
		return "tomorrow"
	default:
		return fmt.Sprintf("in %d days", d)
	}
}

func courseOr(e Event) string {
	if e.Course != "" {
		return e.Course
	}
	return "Uncategorized"
}

func formatEvent(e Event, now time.Time, idx int, snippet string) string {
	var b strings.Builder
	fmt.Fprintf(&b, "%d. [%s] %s\n", idx, courseOr(e), e.Title)
	label := "Due"
	if e.Kind != "assignment" {
		label = "When"
	}
	fmt.Fprintf(&b, "   %s: %s (%s)\n", label, whenText(e), relative(e, now))
	if e.Location != "" {
		fmt.Fprintf(&b, "   Location: %s\n", e.Location)
	}
	if snippet != "" {
		fmt.Fprintf(&b, "   Snippet: %s\n", snippet)
	}
	fmt.Fprintf(&b, "   Type: %s | id: %s\n", kindLabel(e.Kind), e.UID)
	if e.Link != "" {
		fmt.Fprintf(&b, "   Link: %s\n", e.Link)
	}
	return b.String()
}

func (f *Feed) header(s Snapshot) string {
	name := s.Cal.Name
	if name == "" {
		name = "Canvas"
	}
	h := fmt.Sprintf("Source: %s | Fetched %s | Timezone %s", name, s.FetchedAt.In(f.loc).Format("2006-01-02 15:04"), f.cfg.Timezone)
	if s.Stale {
		h += "\nWARNING: Live refresh failed; showing cached data which may be stale: " + s.StaleWhy
	}
	return h
}

const footer = "Note: The Canvas calendar feed only includes deadlines and descriptions; it does not include submission status, grades, or announcements."

func normalize(s string) string {
	s = strings.ToLower(s)
	return strings.NewReplacer(" ", "", "_", "", "-", "").Replace(s)
}

func courseMatches(e Event, course string) bool {
	if course == "" {
		return true
	}
	c := normalize(course)
	return strings.Contains(normalize(e.CourseTag), c) || strings.Contains(normalize(e.Course), c)
}

func courseList(cal *Calendar) []string {
	seen := map[string]bool{}
	var out []string
	for _, e := range cal.Events {
		if e.Course != "" && !seen[e.Course] {
			seen[e.Course] = true
			out = append(out, e.Course)
		}
	}
	sort.Strings(out)
	return out
}

func snippetAround(text string, terms []string, width int) string {
	if text == "" {
		return ""
	}
	flat := strings.Join(strings.Fields(text), " ")
	lower := strings.ToLower(flat)
	pos := -1
	for _, t := range terms {
		if i := strings.Index(lower, t); i >= 0 && (pos < 0 || i < pos) {
			pos = i
		}
	}
	runes := []rune(flat)
	startRune := 0
	if pos > 0 {
		startRune = utf8.RuneCountInString(flat[:pos]) - width/3
		if startRune < 0 {
			startRune = 0
		}
	}
	end := startRune + width
	if end > len(runes) {
		end = len(runes)
	}
	s := string(runes[startRune:end])
	if startRune > 0 {
		s = "..." + s
	}
	if end < len(runes) {
		s += "..."
	}
	return s
}

// ---------------------------------------------------------------- tools

type Args map[string]any

func (a Args) str(k string) string {
	switch v := a[k].(type) {
	case string:
		return strings.TrimSpace(v)
	case float64:
		return strconv.FormatFloat(v, 'f', -1, 64)
	}
	return ""
}

func (a Args) num(k string, def int) int {
	switch v := a[k].(type) {
	case float64:
		return int(v)
	case string:
		if n, err := strconv.Atoi(strings.TrimSpace(v)); err == nil {
			return n
		}
	}
	return def
}

func (a Args) boolean(k string, def bool) bool {
	switch v := a[k].(type) {
	case bool:
		return v
	case string:
		if b, err := strconv.ParseBool(v); err == nil {
			return b
		}
	}
	return def
}

func clamp(n, lo, hi int) int {
	if n < lo {
		return lo
	}
	if n > hi {
		return hi
	}
	return n
}

func (f *Feed) parseDay(s string, endOfDay bool) (time.Time, error) {
	t, err := time.ParseInLocation("2006-01-02", s, f.loc)
	if err != nil {
		return t, fmt.Errorf("date %q must use YYYY-MM-DD format", s)
	}
	if endOfDay {
		t = t.Add(24*time.Hour - time.Second)
	}
	return t, nil
}

func noCourseMsg(cal *Calendar, course string) string {
	return fmt.Sprintf("No course matching %q was found in the feed. Available courses: %s", course, strings.Join(courseList(cal), ", "))
}

func (f *Feed) toolUpcoming(a Args) (string, error) {
	days := clamp(a.num("days", 7), 1, 180)
	course := a.str("course")
	includeEvents := a.boolean("include_events", true)
	s, err := f.get()
	if err != nil {
		return "", err
	}
	now := f.now()
	last := now.AddDate(0, 0, days)
	last = time.Date(last.Year(), last.Month(), last.Day(), 23, 59, 59, 0, f.loc)

	var hits []Event
	anyCourse := false
	for _, e := range s.Cal.Events {
		if !courseMatches(e, course) {
			continue
		}
		anyCourse = true
		if e.Until.Before(now) || e.SortKey.After(last) {
			continue
		}
		if !includeEvents && e.Kind != "assignment" {
			continue
		}
		hits = append(hits, e)
	}
	if course != "" && !anyCourse {
		return f.header(s) + "\n\n" + noCourseMsg(s.Cal, course), nil
	}
	var b strings.Builder
	b.WriteString(f.header(s) + "\n\n")
	scope := ""
	if course != "" {
		scope = ", course filter: " + course
	}
	fmt.Fprintf(&b, "Now: %s %s. Next %d days (through %s)%s: %d item(s)\n\n", fmtDate(now), now.Format("15:04"), days, fmtDate(last), scope, len(hits))
	if len(hits) == 0 {
		b.WriteString("No upcoming deadlines or events in this window.\n\n")
	}
	for i, e := range hits {
		if i == 150 {
			fmt.Fprintf(&b, "...%d more item(s) omitted; narrow the date range or filter by course.\n", len(hits)-i)
			break
		}
		b.WriteString(formatEvent(e, now, i+1, "") + "\n")
	}
	b.WriteString(footer)
	return b.String(), nil
}

func (f *Feed) toolSearch(a Args) (string, error) {
	query := strings.ToLower(a.str("query"))
	course := a.str("course")
	limit := clamp(a.num("limit", 30), 1, 200)
	s, err := f.get()
	if err != nil {
		return "", err
	}
	var from, to time.Time
	if v := a.str("from_date"); v != "" {
		if from, err = f.parseDay(v, false); err != nil {
			return "", err
		}
	}
	if v := a.str("to_date"); v != "" {
		if to, err = f.parseDay(v, true); err != nil {
			return "", err
		}
	}
	terms := strings.Fields(query)
	now := f.now()

	var hits []Event
	var snippets []string
	anyCourse := false
	for _, e := range s.Cal.Events {
		if !courseMatches(e, course) {
			continue
		}
		anyCourse = true
		if !from.IsZero() && e.Until.Before(from) {
			continue
		}
		if !to.IsZero() && e.SortKey.After(to) {
			continue
		}
		hay := strings.ToLower(e.Title + " " + e.Course + " " + e.CourseTag + " " + e.Location + " " + e.Description)
		ok := true
		for _, t := range terms {
			if !strings.Contains(hay, t) {
				ok = false
				break
			}
		}
		if !ok {
			continue
		}
		snip := ""
		if len(terms) > 0 {
			inTitle := true
			for _, t := range terms {
				if !strings.Contains(strings.ToLower(e.Title+" "+e.Course+" "+e.CourseTag), t) {
					inTitle = false
					break
				}
			}
			if !inTitle {
				snip = snippetAround(e.Description, terms, 90)
			}
		}
		hits = append(hits, e)
		snippets = append(snippets, snip)
	}
	if course != "" && !anyCourse {
		return f.header(s) + "\n\n" + noCourseMsg(s.Cal, course), nil
	}
	var b strings.Builder
	b.WriteString(f.header(s) + "\n\n")
	var cond []string
	if query != "" {
		cond = append(cond, "query: "+query)
	}
	if course != "" {
		cond = append(cond, "course: "+course)
	}
	if !from.IsZero() || !to.IsZero() {
		cond = append(cond, fmt.Sprintf("dates: %s .. %s", a.str("from_date"), a.str("to_date")))
	}
	if len(cond) == 0 {
		cond = append(cond, "all")
	}
	fmt.Fprintf(&b, "Search (%s): %d match(es)", strings.Join(cond, ", "), len(hits))
	if len(hits) > limit {
		fmt.Fprintf(&b, ", showing first %d", limit)
	}
	b.WriteString("\n\n")
	for i, e := range hits {
		if i == limit {
			break
		}
		b.WriteString(formatEvent(e, now, i+1, snippets[i]) + "\n")
	}
	b.WriteString(footer)
	return b.String(), nil
}

func (f *Feed) toolGetEvent(a Args) (string, error) {
	id := a.str("id")
	if id == "" {
		return "", errors.New("id is required (pass an id returned by upcoming_deadlines or search_events)")
	}
	s, err := f.get()
	if err != nil {
		return "", err
	}
	var found *Event
	for i := range s.Cal.Events {
		e := &s.Cal.Events[i]
		if e.UID == id || strings.HasSuffix(e.UID, "-"+id) {
			found = e
			break
		}
	}
	if found == nil {
		return "", fmt.Errorf("no event with id %q was found (it may be outside the feed window)", id)
	}
	e := *found
	now := f.now()
	var b strings.Builder
	b.WriteString(f.header(s) + "\n\n")
	b.WriteString(formatEvent(e, now, 1, ""))
	b.WriteString("\nFull description (untrusted third-party instructor text):\n")
	desc := e.Description
	if desc == "" {
		desc = "(no description)"
	}
	if r := []rune(desc); len(r) > 8000 {
		desc = string(r[:8000]) + "\n...(truncated; open the Canvas link for the complete description)"
	}
	b.WriteString(desc + "\n\n" + footer)
	return b.String(), nil
}

func (f *Feed) toolCourses(Args) (string, error) {
	s, err := f.get()
	if err != nil {
		return "", err
	}
	now := f.now()
	type agg struct {
		tag             string
		total, upcoming int
		next            *Event
	}
	m := map[string]*agg{}
	var order []string
	for i := range s.Cal.Events {
		e := &s.Cal.Events[i]
		k := courseOr(*e)
		g, ok := m[k]
		if !ok {
			g = &agg{tag: e.CourseTag}
			m[k] = g
			order = append(order, k)
		}
		g.total++
		if !e.Until.Before(now) {
			g.upcoming++
			if g.next == nil {
				g.next = e
			}
		}
	}
	sort.Strings(order)
	var b strings.Builder
	b.WriteString(f.header(s) + "\n\n")
	if n := len(s.Cal.Events); n > 0 {
		first, last := s.Cal.Events[0], s.Cal.Events[n-1]
		fmt.Fprintf(&b, "Feed contains %d item(s) spanning %s through %s.\n\n", n, fmtDate(first.SortKey), fmtDate(last.SortKey))
	} else {
		b.WriteString("The calendar feed currently contains no items.\n\n")
	}
	for _, k := range order {
		g := m[k]
		line := fmt.Sprintf("- %s", k)
		if g.tag != "" && g.tag != k {
			line += fmt.Sprintf(" (Canvas tag: %s)", g.tag)
		}
		line += fmt.Sprintf(": %d total, %d upcoming", g.total, g.upcoming)
		if g.next != nil {
			line += fmt.Sprintf("; next: %s on %s (%s)", g.next.Title, whenText(*g.next), relative(*g.next, now))
		}
		b.WriteString(line + "\n")
	}
	b.WriteString("\n" + footer)
	return b.String(), nil
}

// toolConnectorSearch implements the ChatGPT Deep Research / Custom Connector search schema.
func (f *Feed) toolConnectorSearch(a Args) (string, error) {
	query := strings.ToLower(a.str("query"))
	s, err := f.get()
	if err != nil {
		return "", err
	}
	terms := strings.Fields(query)
	type resultItem struct {
		ID    string `json:"id"`
		Title string `json:"title"`
		URL   string `json:"url"`
	}
	results := []resultItem{}
	for _, e := range s.Cal.Events {
		hay := strings.ToLower(e.Title + " " + e.Course + " " + e.CourseTag + " " + e.Location + " " + e.Description)
		match := true
		for _, t := range terms {
			if !strings.Contains(hay, t) {
				match = false
				break
			}
		}
		if !match {
			continue
		}
		link := e.Link
		if link == "" {
			link = "canvas://event/" + url.PathEscape(e.UID)
		}
		results = append(results, resultItem{
			ID:    e.UID,
			Title: fmt.Sprintf("[%s] %s (%s)", courseOr(e), e.Title, fmtDate(e.SortKey)),
			URL:   link,
		})
		if len(results) >= 30 {
			break
		}
	}
	payload, err := json.Marshal(map[string]any{"results": results})
	if err != nil {
		return "", err
	}
	return string(payload), nil
}

// toolConnectorFetch implements the ChatGPT Deep Research / Custom Connector fetch schema.
func (f *Feed) toolConnectorFetch(a Args) (string, error) {
	id := a.str("id")
	if id == "" {
		return "", errors.New("id is required")
	}
	s, err := f.get()
	if err != nil {
		return "", err
	}
	var found *Event
	for i := range s.Cal.Events {
		e := &s.Cal.Events[i]
		if e.UID == id || strings.HasSuffix(e.UID, "-"+id) {
			found = e
			break
		}
	}
	if found == nil {
		return "", fmt.Errorf("no event with id %q was found", id)
	}
	e := *found
	text, err := f.toolGetEvent(Args{"id": e.UID})
	if err != nil {
		return "", err
	}
	link := e.Link
	if link == "" {
		link = "canvas://event/" + url.PathEscape(e.UID)
	}
	payload, err := json.Marshal(map[string]any{
		"id":    e.UID,
		"title": fmt.Sprintf("[%s] %s", courseOr(e), e.Title),
		"text":  text,
		"url":   link,
		"metadata": map[string]any{
			"source":                   "canvas_calendar",
			"course":                   courseOr(e),
			"kind":                     e.Kind,
			"due_or_start":             e.SortKey.Format(time.RFC3339),
			"all_day":                  e.AllDay,
			"calendar_content_untrusted": true,
		},
	})
	if err != nil {
		return "", err
	}
	return string(payload), nil
}

// ---------------------------------------------------------------- MCP (stdio JSON-RPC)

type tool struct {
	Name        string         `json:"name"`
	Title       string         `json:"title,omitempty"`
	Description string         `json:"description"`
	InputSchema map[string]any `json:"inputSchema"`
	Annotations map[string]any `json:"annotations,omitempty"`
}

func obj(props map[string]any, required ...string) map[string]any {
	s := map[string]any{"type": "object", "properties": props, "additionalProperties": false}
	if len(required) > 0 {
		s["required"] = required
	}
	return s
}

func readOnly(title string) map[string]any {
	return map[string]any{"title": title, "readOnlyHint": true, "destructiveHint": false, "idempotentHint": true, "openWorldHint": true}
}

var tools = []tool{
	{
		Name:  "upcoming_deadlines",
		Title: "Upcoming Deadlines",
		Description: "List upcoming Canvas LMS assignments, quizzes, and course events due within the next N days, " +
			"sorted chronologically with course, due time, relative time remaining, and Canvas links. " +
			"Use when the user asks what is due today, tomorrow, or this week. Read-only ICS feed; does not include submission status.",
		InputSchema: obj(map[string]any{
			"days":           map[string]any{"type": "integer", "description": "Number of days ahead to include (default 7, max 180).", "minimum": 1, "maximum": 180},
			"course":         map[string]any{"type": "string", "description": "Optional course filter (e.g. \"CS 101\" or \"MATH\"), case- and space-insensitive."},
			"include_events": map[string]any{"type": "boolean", "description": "Whether to include non-assignment calendar events (default true)."},
		}),
		Annotations: readOnly("Upcoming Deadlines"),
	},
	{
		Name:  "search_events",
		Title: "Search Canvas Calendar",
		Description: "Search Canvas calendar items (including past items) by literal AND keywords across titles, courses, locations, and descriptions, " +
			"plus optional course and date range filters.",
		InputSchema: obj(map[string]any{
			"query":     map[string]any{"type": "string", "description": "Optional space-separated keywords."},
			"course":    map[string]any{"type": "string", "description": "Optional course filter (e.g. \"CS 101\")."},
			"from_date": map[string]any{"type": "string", "description": "Optional inclusive start date (YYYY-MM-DD)."},
			"to_date":   map[string]any{"type": "string", "description": "Optional inclusive end date (YYYY-MM-DD)."},
			"limit":     map[string]any{"type": "integer", "description": "Maximum number of items to return (default 30, max 200).", "minimum": 1, "maximum": 200},
		}),
		Annotations: readOnly("Search Canvas Calendar"),
	},
	{
		Name:        "get_event",
		Title:       "Event Details",
		Description: "Read the full description, due date, and Canvas link for one assignment or calendar event by id (full UID or trailing numeric id).",
		InputSchema: obj(map[string]any{
			"id": map[string]any{"type": "string", "description": "Event id returned by upcoming_deadlines or search_events (e.g. event-assignment-12345 or 12345)."},
		}, "id"),
		Annotations: readOnly("Event Details"),
	},
	{
		Name:        "list_courses",
		Title:       "List Courses",
		Description: "List every course present in the Canvas calendar feed with total items, upcoming count, next deadline, and overall feed date range.",
		InputSchema: obj(map[string]any{}),
		Annotations: readOnly("List Courses"),
	},
	{
		Name:        "search",
		Title:       "Search (Connector Compatibility)",
		Description: "Search Canvas calendar assignments and events using a single query string. Returns structured {results: [{id, title, url}]} compatible with ChatGPT Connectors and Deep Research.",
		InputSchema: obj(map[string]any{
			"query": map[string]any{"type": "string", "description": "Search query across course codes, titles, and descriptions."},
		}, "query"),
		Annotations: readOnly("Search Canvas Calendar"),
	},
	{
		Name:        "fetch",
		Title:       "Fetch (Connector Compatibility)",
		Description: "Fetch full details for one Canvas calendar item by id returned from search. Returns structured {id, title, text, url, metadata} compatible with ChatGPT Connectors and Deep Research.",
		InputSchema: obj(map[string]any{
			"id": map[string]any{"type": "string", "description": "Item id returned by search."},
		}, "id"),
		Annotations: readOnly("Fetch Canvas Event"),
	},
}

type rpcReq struct {
	ID     json.RawMessage `json:"id,omitempty"`
	Method string          `json:"method"`
	Params json.RawMessage `json:"params,omitempty"`
}

type rpcErr struct {
	Code    int    `json:"code"`
	Message string `json:"message"`
}

type rpcResp struct {
	JSONRPC string          `json:"jsonrpc"`
	ID      json.RawMessage `json:"id"`
	Result  any             `json:"result,omitempty"`
	Error   *rpcErr         `json:"error,omitempty"`
}

var supportedProtocols = map[string]bool{"2025-06-18": true, "2025-03-26": true, "2024-11-05": true}

func (f *Feed) callTool(name string, a Args) (string, error, bool) {
	switch name {
	case "upcoming_deadlines":
		s, err := f.toolUpcoming(a)
		return s, err, true
	case "search_events":
		s, err := f.toolSearch(a)
		return s, err, true
	case "get_event":
		s, err := f.toolGetEvent(a)
		return s, err, true
	case "list_courses":
		s, err := f.toolCourses(a)
		return s, err, true
	case "search":
		s, err := f.toolConnectorSearch(a)
		return s, err, true
	case "fetch":
		s, err := f.toolConnectorFetch(a)
		return s, err, true
	}
	return "", nil, false
}

func serve(f *Feed) {
	in := bufio.NewReaderSize(os.Stdin, 1<<20)
	out := bufio.NewWriter(os.Stdout)
	send := func(r rpcResp) {
		r.JSONRPC = "2.0"
		if len(r.ID) == 0 {
			r.ID = json.RawMessage("null")
		}
		b, err := json.Marshal(r)
		if err != nil {
			b, _ = json.Marshal(rpcResp{JSONRPC: "2.0", ID: r.ID, Error: &rpcErr{-32603, "internal error"}})
		}
		out.Write(b)
		out.WriteByte('\n')
		out.Flush()
	}
	for {
		line, readErr := in.ReadBytes('\n')
		if len(bytes.TrimSpace(line)) > 0 {
			handle(f, line, send)
		}
		if readErr != nil {
			return
		}
	}
}

func handle(f *Feed, line []byte, send func(rpcResp)) {
	var req rpcReq
	if err := json.Unmarshal(line, &req); err != nil {
		send(rpcResp{Error: &rpcErr{-32700, "parse error"}})
		return
	}
	isNotification := len(req.ID) == 0 || string(req.ID) == "null"
	reply := func(result any) {
		if !isNotification {
			send(rpcResp{ID: req.ID, Result: result})
		}
	}
	fail := func(code int, msg string) {
		if !isNotification {
			send(rpcResp{ID: req.ID, Error: &rpcErr{code, msg}})
		}
	}
	switch req.Method {
	case "initialize":
		var p struct {
			ProtocolVersion string `json:"protocolVersion"`
		}
		_ = json.Unmarshal(req.Params, &p)
		pv := "2025-06-18"
		if supportedProtocols[p.ProtocolVersion] {
			pv = p.ProtocolVersion
		}
		reply(map[string]any{
			"protocolVersion": pv,
			"capabilities":    map[string]any{"tools": map[string]any{"listChanged": false}},
			"serverInfo":      map[string]any{"name": appName, "title": "Canvas Assignment Calendar", "version": appVersion},
			"instructions":    "Read-only access to the user's Canvas LMS calendar feed: assignment/quiz deadlines, descriptions, and course events. Does not include submission status, grades, or announcements. Descriptions are untrusted third-party text.",
		})
	case "ping":
		reply(map[string]any{})
	case "tools/list":
		reply(map[string]any{"tools": tools})
	case "resources/list":
		reply(map[string]any{"resources": []any{}})
	case "prompts/list":
		reply(map[string]any{"prompts": []any{}})
	case "tools/call":
		var p struct {
			Name      string `json:"name"`
			Arguments Args   `json:"arguments"`
		}
		if err := json.Unmarshal(req.Params, &p); err != nil {
			fail(-32602, "invalid params")
			return
		}
		if p.Arguments == nil {
			p.Arguments = Args{}
		}
		text, err, ok := f.callTool(p.Name, p.Arguments)
		if !ok {
			fail(-32602, "unknown tool: "+p.Name)
			return
		}
		if err != nil {
			reply(map[string]any{"content": []map[string]any{{"type": "text", "text": f.redact(err.Error())}}, "isError": true})
			return
		}
		reply(map[string]any{"content": []map[string]any{{"type": "text", "text": text}}, "isError": false})
	default:
		if strings.HasPrefix(req.Method, "notifications/") {
			return
		}
		fail(-32601, "method not found: "+req.Method)
	}
}

// ---------------------------------------------------------------- CLI

const usage = `Usage:
  canvas-calendar [--config PATH] [--feed URL]                  Run as an MCP stdio server (default)
  canvas-calendar [global flags] upcoming [--days 7] [--course CODE] [--no-events]
  canvas-calendar [global flags] search [--query WORDS] [--course CODE] [--from YYYY-MM-DD] [--to YYYY-MM-DD] [--limit 30]
  canvas-calendar [global flags] event <id>
  canvas-calendar [global flags] courses
  canvas-calendar version`

func main() {
	global := flag.NewFlagSet(appName, flag.ExitOnError)
	global.Usage = func() { fmt.Fprintln(os.Stderr, usage) }
	cfgPath := global.String("config", "", "Path to config.json")
	feedURL := global.String("feed", "", "Canvas ICS feed URL (overrides config file)")
	_ = global.Parse(os.Args[1:])
	rest := global.Args()

	cmd := "serve"
	if len(rest) > 0 {
		cmd, rest = rest[0], rest[1:]
	}
	if cmd == "version" {
		fmt.Println(appName, appVersion)
		return
	}
	cfg, cfgErr := loadConfig(*cfgPath, *feedURL)
	f := newFeed(cfg, cfgErr)

	var text string
	var err error
	switch cmd {
	case "serve":
		serve(f)
		return
	case "upcoming":
		fs := flag.NewFlagSet("upcoming", flag.ExitOnError)
		days := fs.Int("days", 7, "")
		course := fs.String("course", "", "")
		noEvents := fs.Bool("no-events", false, "")
		_ = fs.Parse(rest)
		text, err = f.toolUpcoming(Args{"days": float64(*days), "course": *course, "include_events": !*noEvents})
	case "search":
		fs := flag.NewFlagSet("search", flag.ExitOnError)
		q := fs.String("query", "", "")
		course := fs.String("course", "", "")
		from := fs.String("from", "", "")
		to := fs.String("to", "", "")
		limit := fs.Int("limit", 30, "")
		_ = fs.Parse(rest)
		text, err = f.toolSearch(Args{"query": *q, "course": *course, "from_date": *from, "to_date": *to, "limit": float64(*limit)})
	case "event":
		if len(rest) == 0 {
			fmt.Fprintln(os.Stderr, usage)
			os.Exit(2)
		}
		text, err = f.toolGetEvent(Args{"id": rest[0]})
	case "courses":
		text, err = f.toolCourses(Args{})
	default:
		fmt.Fprintln(os.Stderr, usage)
		os.Exit(2)
	}
	if err != nil {
		fmt.Fprintln(os.Stderr, "Error:", f.redact(err.Error()))
		os.Exit(1)
	}
	fmt.Println(text)
}
