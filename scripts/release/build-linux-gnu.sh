#!/usr/bin/env bash

# Build the Linux GNU release binary against the oldest glibc it supports.
#
# A dynamically linked binary needs the glibc symbol versions of the system it
# was linked on. The x86_64 v0.12.1 binary was linked on ubuntu-latest (glibc
# 2.43) and bound three libm functions to GLIBC_2.43, so it did not start on
# Debian 13 or any RHEL (#2692). Linking inside AlmaLinux 8 (glibc 2.28) keeps
# the binary usable there and on everything newer, whatever the runner image is.

set -euo pipefail

target="${1:?usage: build-linux-gnu.sh <x86_64|aarch64>-unknown-linux-gnu}"
case "${target}" in
  x86_64-unknown-linux-gnu | aarch64-unknown-linux-gnu) ;;
  *)
    echo "::error::not a Linux GNU release target: ${target}"
    exit 1
    ;;
esac

max_glibc="2.28"
base_image="docker.io/library/almalinux:8@sha256:768bedc30fe0a536adb0a65d2eddb7caad364e514fbddd0ae9e026975f590342"
builder_image="office2pdf-linux-gnu-builder"

docker build --tag "${builder_image}" - <<DOCKERFILE
FROM ${base_image}
RUN dnf install -y gcc
DOCKERFILE

# The host resolves and downloads; the container compiles without a network,
# as the host user, with the host's toolchain.
cargo fetch --locked --target "${target}"
sysroot="$(rustc --print sysroot)"
cargo_home="${CARGO_HOME:-${HOME}/.cargo}"
docker run --rm --network none \
  --user "$(id -u):$(id -g)" \
  --volume "${PWD}:${PWD}" --workdir "${PWD}" \
  --volume "${sysroot}:${sysroot}:ro" \
  --volume "${cargo_home}:${cargo_home}" \
  --env "CARGO_HOME=${cargo_home}" \
  --env "PATH=${sysroot}/bin:/usr/bin:/bin" \
  "${builder_image}" \
  cargo build --locked --offline --release -p office2pdf-cli --target "${target}"

binary="target/${target}/release/office2pdf"
symbols="$(objdump -T "${binary}")"
needed="$(grep -oE 'GLIBC_[0-9]+(\.[0-9]+)+' <<<"${symbols}" | sort -V | tail -n 1 || true)"
if [[ -z "${needed}" ]]; then
  echo "::error::${binary} lists no glibc symbol versions"
  exit 1
fi
newest="$(printf '%s\n' "${needed#GLIBC_}" "${max_glibc}" | sort -V | tail -n 1)"
if [[ "${newest}" != "${max_glibc}" ]]; then
  echo "::error::${binary} needs ${needed}, newer than glibc ${max_glibc}"
  exit 1
fi

# The dynamic loader checks every symbol version before main runs.
docker run --rm --network none --volume "${PWD}/${binary}:/office2pdf:ro" \
  "${base_image}" /office2pdf --version
echo "${binary} needs glibc ${needed#GLIBC_} or newer (limit ${max_glibc})"
