#!/usr/bin/env bash
# Download, build and cache the external reference libraries used by bench/.
# Sources live outside the repository so the core library gains no dependency.
set -euo pipefail

ROOT="$(cd "$(dirname "$0")/.." && pwd)"
CACHE="${BENCH_DEPS_DIR:-/tmp/opencode/bench-deps}"
SRC="$CACHE/src"
BUILD="$CACHE/build"

mkdir -p "$SRC" "$BUILD" "$ROOT/bench/build"

fetch() {
  local url="$1" archive="$2" sha="$3" dir="$4"
  if [[ ! -d "$SRC/$dir" ]]; then
    curl -L --fail --silent --show-error -o "$SRC/$archive" "$url"
    echo "$sha  $SRC/$archive" | sha256sum -c --quiet
    case "$archive" in
      *.tar.xz) tar -xf "$SRC/$archive" -C "$SRC" ;;
      *) tar -xzf "$SRC/$archive" -C "$SRC" ;;
    esac
  fi
}

fetch \
  https://github.com/jmcnamara/libxlsxwriter/archive/refs/tags/v1.2.5.tar.gz \
  libxlsxwriter.tar.gz \
  41b7d307d7b579dada6a007b97b0b74d2e3068e1cf3f8b4a7774421873477215 \
  libxlsxwriter-1.2.5

fetch \
  https://github.com/brechtsanders/xlsxio/releases/download/0.2.37/xlsxio-0.2.37.tar.xz \
  xlsxio-0.2.37.tar.xz \
  b36656fbf434c774094f900fa3f3f1cf19daed3058bb2aee93f76831f262ff81 \
  xlsxio-0.2.37

fetch \
  https://github.com/Troldal/OpenXLSX/archive/refs/tags/v0.5.1.tar.gz \
  OpenXLSX.tar.gz \
  ad31b3774772c163472ec016020df66743879cbe3eaac770be3e198d950286b9 \
  OpenXLSX-0.5.1

# OpenXLSX 0.5.1 asks for pugixml::static, but Debian/Arch CMake packages
# provide pugixml::pugixml. Only the benchmark copy is patched.
if grep -q 'set(PUGIXML_TARGET pugixml::static)' "$SRC/OpenXLSX-0.5.1/CMakeLists.txt"; then
  sed -i 's/set(PUGIXML_TARGET pugixml::static)/set(PUGIXML_TARGET pugixml::pugixml)/' \
    "$SRC/OpenXLSX-0.5.1/CMakeLists.txt"
fi

make -C "$SRC/libxlsxwriter-1.2.5" -j"$(nproc)" >/dev/null
make -C "$SRC/xlsxio-0.2.37" -f Makefile -j"$(nproc)" >/dev/null

cmake -S "$SRC/OpenXLSX-0.5.1" -B "$BUILD/openxlsx" \
  -DCMAKE_BUILD_TYPE=Release \
  -DOPENXLSX_BUILD_SAMPLES=OFF \
  -DOPENXLSX_BUILD_TESTS=OFF \
  -DBUILD_SHARED_LIBS=OFF \
  -DCMAKE_POLICY_VERSION_MINIMUM=3.5 \
  -DOPENXLSX_LOCAL_PACKAGES_ONLY=ON \
  -DOPENXLSX_ENABLE_LIBZIP=ON >/dev/null
cmake --build "$BUILD/openxlsx" -j"$(nproc)" >/dev/null

cargo build --manifest-path "$ROOT/bench/rust/Cargo.toml" --release >/dev/null
cp "$ROOT"/bench/rust/target/release/{generate,read_calamine,write_rust_xlsxwriter} \
  "$ROOT/bench/build/"

nim c -d:release --mm:orc --path:"$ROOT" \
  --out:"$ROOT/bench/build/read_xl" "$ROOT/bench/nim/bench_read_xl.nim" >/dev/null
nim c -d:release --mm:orc --path:"$ROOT" \
  --out:"$ROOT/bench/build/read_xl_stream" "$ROOT/bench/nim/bench_read_xl_stream.nim" >/dev/null
nim c -d:release --mm:orc --path:"$ROOT" \
  --out:"$ROOT/bench/build/write_xl" "$ROOT/bench/nim/bench_write_xl.nim" >/dev/null
nim c -d:release --mm:orc --path:"$ROOT" \
  --out:"$ROOT/bench/build/write_stream_xl" "$ROOT/bench/nim/bench_write_stream.nim" >/dev/null
nim c -d:release --mm:orc --threads:on --path:"$ROOT" \
  --out:"$ROOT/bench/build/compress_blocks_xl" \
  "$ROOT/bench/nim/bench_compress_blocks.nim" >/dev/null

gcc -O2 -I"$SRC/libxlsxwriter-1.2.5/include" \
  "$ROOT/bench/c/write_libxlsxwriter.c" \
  "$SRC/libxlsxwriter-1.2.5/src/libxlsxwriter.a" \
  -lz -lm -lpthread -o "$ROOT/bench/build/write_libxlsxwriter"

gcc -O2 -I"$SRC/xlsxio-0.2.37/include" \
  "$ROOT/bench/c/read_xlsxio.c" \
  -L"$SRC/xlsxio-0.2.37" -lxlsxio_read \
  -Wl,-rpath,"$SRC/xlsxio-0.2.37" -lminizip -lexpat -lz \
  -o "$ROOT/bench/build/read_xlsxio"
gcc -O2 -I"$SRC/xlsxio-0.2.37/include" \
  "$ROOT/bench/c/write_xlsxio.c" \
  -L"$SRC/xlsxio-0.2.37" -lxlsxio_write \
  -Wl,-rpath,"$SRC/xlsxio-0.2.37" -lminizip -lexpat -lz \
  -o "$ROOT/bench/build/write_xlsxio"

OPENXLSX_INC=(
  -I"$SRC/OpenXLSX-0.5.1/OpenXLSX"
  -I"$SRC/OpenXLSX-0.5.1/OpenXLSX/headers"
  -I"$BUILD/openxlsx/OpenXLSX"
)
g++ -O2 -std=c++17 "${OPENXLSX_INC[@]}" \
  "$ROOT/bench/cpp/read_openxlsx.cpp" \
  -L"$BUILD/openxlsx/output" -lOpenXLSX $(pkg-config --libs libzip pugixml) \
  -o "$ROOT/bench/build/read_openxlsx"
g++ -O2 -std=c++17 "${OPENXLSX_INC[@]}" \
  "$ROOT/bench/cpp/write_openxlsx.cpp" \
  -L"$BUILD/openxlsx/output" -lOpenXLSX $(pkg-config --libs libzip pugixml) \
  -o "$ROOT/bench/build/write_openxlsx"

echo "bench binaries are ready in $ROOT/bench/build"
