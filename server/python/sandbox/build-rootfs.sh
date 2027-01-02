#!/usr/bin/env bash
# Builds the sandbox's root disk image from the Dockerfile beside this script.
#   build-rootfs.sh <output.ext4>
# Needs Docker and e2fsprogs, and root for the export so that file owners survive.
set -euo pipefail
out=${1:?usage: build-rootfs.sh <output.ext4>}
here=$(cd "$(dirname "$0")" && pwd)
tag=ovpy-rootfs:build
work=$(mktemp -d)
trap 'sudo rm -rf "$work"' EXIT

docker build --quiet --tag "$tag" --file "$here/Dockerfile" "$here/.."
container=$(docker create "$tag")
mkdir "$work/root"
docker export "$container" | sudo tar -x -C "$work/root"
docker rm "$container" >/dev/null
# Mount points the guest needs, which an exported container may lack or hold with the wrong mode.
sudo mkdir -p "$work/root/tmp" "$work/root/proc" "$work/root/dev"
size_mb=$(( $(sudo du -sm "$work/root" | cut -f1) * 12 / 10 + 64 ))
truncate -s "${size_mb}M" "$out"
sudo mkfs.ext4 -q -F -d "$work/root" "$out"
sudo chown "$(id -u):$(id -g)" "$out"
sha256sum "$out"
