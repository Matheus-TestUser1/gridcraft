#!/usr/bin/env bash
# Fork-only validation of unmerged proposals. Never selects a release dependency.
set -euo pipefail
repo_root="$(pwd -P)"
libs_root="$(dirname "$repo_root")/craft-libs"
staging_rev=9fbf16d80ade49e760987e69e408f21f81afb9fd
if [[ ! -e "$libs_root" ]]; then
  git init --quiet "$libs_root"
  git -C "$libs_root" remote add origin https://github.com/Matheus-TestUser1/craft-libs.git
  git -C "$libs_root" fetch --depth=1 origin "$staging_rev"
  git -C "$libs_root" checkout --quiet --detach FETCH_HEAD
fi
[[ "$(git -C "$libs_root" rev-parse HEAD)" == "$staging_rev" ]] || {
  echo 'Existing craft-libs checkout differs from the recorded staging revision.' >&2
  exit 1
}
[[ -z "$(git -C "$libs_root" status --porcelain)" ]] || {
  echo 'Existing craft-libs checkout has uncommitted changes.' >&2
  exit 1
}
printf 'Fork staging validation. GridCraft %s; craft-libs %s\n' "$(git rev-parse HEAD)" "$staging_rev"
exec bash scripts/prepare-vba-tests.sh
