#!/bin/sh
MAUTRIX_VERSION=$(cat go.mod | grep 'maunium.net/go/mautrix ' | awk '{ print $2 }' | head -n1)
GO_LDFLAGS="-s -w -X main.Tag=$(git describe --exact-match --tags 2>/dev/null) -X main.Commit=$(git rev-parse HEAD) -X 'main.BuildTime=`date -Iseconds`' -X 'maunium.net/go/mautrix.GoModVersion=$MAUTRIX_VERSION'"

# On FreeBSD, the bundled SQLite (mattn/go-sqlite3) references __signbit,
# which lives in libm. The Go linker doesn't add -lm on its own.
if [ "$(go env GOOS)" = "freebsd" ]; then
	export CGO_LDFLAGS="${CGO_LDFLAGS:+$CGO_LDFLAGS }-lm"
fi

go build -ldflags="$GO_LDFLAGS" "$@" ./cmd/mautrix-teams
