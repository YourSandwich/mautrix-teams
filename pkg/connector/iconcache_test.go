// mautrix-teams - A Matrix-Microsoft Teams puppeting bridge.
// Copyright (C) 2026 Sandwich
//
// This program is free software: you can redistribute it and/or modify
// it under the terms of the GNU Affero General Public License as published by
// the Free Software Foundation, either version 3 of the License, or
// (at your option) any later version.
//
// This program is distributed in the hope that it will be useful,
// but WITHOUT ANY WARRANTY; without even the implied warranty of
// MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.  See the
// GNU Affero General Public License for more details.
//
// You should have received a copy of the GNU Affero General Public License
// along with this program.  If not, see <https://www.gnu.org/licenses/>.
package connector

import (
	"bytes"
	"encoding/json"
	"os"
	"path/filepath"
	"slices"
	"testing"

	"github.com/rs/zerolog"
	"maunium.net/go/mautrix/id"
)

const cachedIcon = id.ContentURIString("mxc://example.org/cached")

// refusedFile is a cache file nobody can write, root included: its folder is a regular file.
func refusedFile(t *testing.T) string {
	blocker := filepath.Join(t.TempDir(), "blocker")
	if err := os.WriteFile(blocker, nil, 0o600); err != nil {
		t.Fatal(err)
	}
	return filepath.Join(blocker, "icon")
}

// writeLogged runs writeIconCache with a JSON logger and returns what it logged.
func writeLogged(files []string) []byte {
	var out bytes.Buffer
	log := zerolog.New(&out)
	writeIconCache(&log, files, cachedIcon)
	return out.Bytes()
}

func TestIconCacheFilesTryTheWorkingDirectoryThenUserCacheThenTemp(t *testing.T) {
	cwd, cache, tmp := t.TempDir(), t.TempDir(), t.TempDir()
	t.Chdir(cwd)
	t.Setenv("XDG_CACHE_HOME", cache)
	t.Setenv("TMPDIR", tmp)
	files := iconCacheFiles()
	var dirs []string
	for _, file := range files {
		dirs = append(dirs, filepath.Dir(file))
	}
	if want := []string{cwd, cache, tmp}; !slices.Equal(dirs, want) {
		t.Errorf("icon cache folders %q, want %q", dirs, want)
	}
}

func TestIconCacheReadTakesTheFirstFileHoldingAnIcon(t *testing.T) {
	dir := t.TempDir()
	empty, later, last := filepath.Join(dir, "empty"), filepath.Join(dir, "later"), filepath.Join(dir, "last")
	for file, content := range map[string]string{empty: "", later: string(cachedIcon), last: "mxc://example.org/last"} {
		if err := os.WriteFile(file, []byte(content), 0o600); err != nil {
			t.Fatal(err)
		}
	}
	if got := readIconCache([]string{filepath.Join(dir, "missing"), empty, later, last}); got != cachedIcon {
		t.Errorf("read %q, want %q from the first non-empty file", got, cachedIcon)
	}
	if got := readIconCache([]string{filepath.Join(dir, "missing"), empty}); got != "" {
		t.Errorf("read %q from no icon at all, want none", got)
	}
}

func TestIconCacheWriteFallsThroughARefusedFileAndStops(t *testing.T) {
	taker, after := filepath.Join(t.TempDir(), "icon"), filepath.Join(t.TempDir(), "icon")
	logged := writeLogged([]string{refusedFile(t), taker, after})
	if data, err := os.ReadFile(taker); err != nil || id.ContentURIString(data) != cachedIcon {
		t.Errorf("the second file holds %q (%v), want %q", data, err, cachedIcon)
	}
	if _, err := os.Stat(after); err == nil {
		t.Error("a file after the one that took the icon was written too")
	}
	if len(logged) != 0 {
		t.Errorf("logged %s though a file took the icon", logged)
	}
}

func TestIconCacheWriteMakesAMissingFolder(t *testing.T) {
	folder := filepath.Join(t.TempDir(), "home", ".cache")
	writeLogged([]string{filepath.Join(folder, "icon")})
	if data, err := os.ReadFile(filepath.Join(folder, "icon")); err != nil || id.ContentURIString(data) != cachedIcon {
		t.Errorf("the file in the missing folder holds %q (%v), want %q", data, err, cachedIcon)
	}
	info, err := os.Stat(folder)
	if err != nil {
		t.Fatal(err)
	}
	if mode := info.Mode().Perm(); mode != 0o700 {
		t.Errorf("the made folder has mode %v, want 0700", mode)
	}
}

func TestIconCacheWriteWarnsWithEveryPathWhenAllRefuse(t *testing.T) {
	files := []string{refusedFile(t), refusedFile(t)}
	logged := writeLogged(files)
	for _, file := range files {
		if _, err := os.Stat(file); err == nil {
			t.Errorf("%s was written though it refuses", file)
		}
	}
	var entry struct {
		Level, Error string
		Paths        []string
	}
	if err := json.Unmarshal(logged, &entry); err != nil {
		t.Fatalf("logged %q, want one JSON entry: %v", logged, err)
	}
	if entry.Level != "warn" || entry.Error == "" || !slices.Equal(entry.Paths, files) {
		t.Errorf("logged level %q, error %q and paths %q, want warn, the reasons and %q", entry.Level, entry.Error, entry.Paths, files)
	}
}
