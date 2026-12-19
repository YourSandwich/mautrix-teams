#!/bin/sh
# Fails unless CHANGELOG.md has a "## [VERSION]" section with text beyond its headings and
# docs/release-notes/vVERSION.md holds text. The release workflow runs it for the tag it publishes, before the release.
set -eu
ver=${1:?usage: check-release-notes.sh VERSION}
notes="docs/release-notes/v${ver}.md"
if ! awk -v h="## [${ver}]" '
	index($0, h) == 1 { on = 1; next }
	on && /^## / { exit }
	on && /[^[:space:]]/ && !/^#/ { n++ }
	END { exit n ? 0 : 1 }' CHANGELOG.md; then
	echo "CHANGELOG.md has no \"## [${ver}]\" section with text in it" >&2
	exit 1
fi
if ! grep -q '[^[:space:]]' "$notes" 2> /dev/null; then
	echo "${notes} is missing or empty" >&2
	exit 1
fi
