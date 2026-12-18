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
	"slices"
	"testing"

	up "go.mau.fi/util/configupgrade"
	"gopkg.in/yaml.v3"
)

// deadKeys are network config keys no code ever read; configs written before
// they left still carry them, beside a key that is read.
var deadKeys = []string{"mute_chats_by_default", "backfill", "endpoints"}

const configWithDeadKeys = `
mark_deleted_as_edit: true
mute_chats_by_default: true
backfill:
    conversation_count: 20
    enabled: true
endpoints:
    chat_svc: "https://chat.example.test"
    auth_svc: ""
    mt: ""
    trouter: ""
    ams: ""
`

func topKeys(t *testing.T, doc string) []string {
	t.Helper()
	var root yaml.Node
	if err := yaml.Unmarshal([]byte(doc), &root); err != nil {
		t.Fatal(err)
	}
	if len(root.Content) != 1 || root.Content[0].Kind != yaml.MappingNode {
		t.Fatalf("not one mapping: %q", doc)
	}
	var keys []string
	for pair := range slices.Chunk(root.Content[0].Content, 2) {
		keys = append(keys, pair[0].Value)
	}
	return keys
}

func TestExampleConfigPromisesNoDeadKeys(t *testing.T) {
	keys := topKeys(t, ExampleConfig)
	for _, dead := range deadKeys {
		if slices.Contains(keys, dead) {
			t.Errorf("the example config still offers %q, which nothing reads", dead)
		}
	}
}

func TestConfigWithDeadKeysStillLoads(t *testing.T) {
	if cfg := loadConfig(t, configWithDeadKeys); !cfg.MarkDeletedAsEdit {
		t.Error("a key beside the dead ones was lost")
	}
}

func TestConfigUpgradeDropsDeadKeys(t *testing.T) {
	example, _, upgrader := (&TeamsConnector{}).GetConfig()
	out, err := up.DoBytes([]byte(configWithDeadKeys), up.MergeUpgraders(example, upgrader))
	if err != nil {
		t.Fatal(err)
	}
	keys := topKeys(t, string(out))
	for _, dead := range deadKeys {
		if slices.Contains(keys, dead) {
			t.Errorf("the upgraded config kept %q", dead)
		}
	}
	var cfg Config
	if err := yaml.Unmarshal(out, &cfg); err != nil {
		t.Fatal(err)
	}
	if !cfg.MarkDeletedAsEdit {
		t.Error("the upgrade lost mark_deleted_as_edit")
	}
}
