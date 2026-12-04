#!/bin/sh
# Publishes a new version; installed copies pick it up on their next start.
# Usage: ./release.sh 1.2.0
set -e
cd "$(dirname "$0")"
echo "$1" | grep -Eqx '[0-9]+\.[0-9]+\.[0-9]+' || { echo "Usage: ./release.sh 1.2.0" >&2; exit 1; }
sed -i "s/<version value=\"[^\"]*\"/<version value=\"$1\"/" extension/description.xml
./build.sh
git add -A
git diff --cached --quiet || git commit -m "Release $1"
git tag "v$1"
git push origin HEAD "v$1"
gh release create "v$1" libre-code.oxt --title "$1" --generate-notes
