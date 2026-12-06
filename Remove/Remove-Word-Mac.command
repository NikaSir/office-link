#!/bin/bash
set -eu
base="$(cd "$(dirname "$0")" && pwd -P)"
exec /bin/bash "$base/../Support/Mac/word-mac.sh" remove
