#!/bin/bash
# 分块并发下载 GitHub Actions 产物并合并（12 份并发）
set -e
cd "$(dirname "$0")/.."   # 回到仓库根目录

REPO="${REPO:-iPhone2018/PerformanceDashboard}"
ARTIFACT_ID="${ARTIFACT_ID:?请通过环境变量 ARTIFACT_ID 指定产物ID}"
ARTIFACT_NAME="${ARTIFACT_NAME:-artifact}"
SIZE="${SIZE:?请通过环境变量 SIZE 指定产物字节数}"
N="${N:-12}"
CH=$(( (SIZE + N - 1) / N ))
EXPECT_SHA256="${EXPECT_SHA256:-}"
PROXY="${PROXY-http://127.0.0.1:7897}"

ZIP="dist/${ARTIFACT_NAME}.zip"
OUT="dist/${ARTIFACT_NAME}"
CURL_PROXY=()
if [ -n "$PROXY" ]; then CURL_PROXY=(-x "$PROXY"); fi

rm -rf dist/chunks "$ZIP"
mkdir -p dist/chunks

# 每次都重新换取签名地址（签名有时效）
TOKEN=$(gh auth token)
URL=$(curl -sI "${CURL_PROXY[@]}" -H "Authorization: Bearer $TOKEN" \
  "https://api.github.com/repos/${REPO}/actions/artifacts/${ARTIFACT_ID}/zip" \
  | tr -d '\r' | awk 'tolower($1)=="location:"{print $2}')
if [ -z "$URL" ]; then echo "[!] 未获取到下载地址"; exit 1; fi
echo "[*] 签名地址已获取"

export URL PROXY
pids=()
for i in $(seq 0 $((N-1))); do
  s=$((i*CH)); e=$((s+CH-1))
  if [ $e -ge $SIZE ]; then e=$((SIZE-1)); fi
  (
    ok=0
    for try in 1 2 3; do
      if curl -s "${CURL_PROXY[@]}" -r "${s}-${e}" -o "dist/chunks/part_${i}" "$URL"; then
        got=$(stat -f%z "dist/chunks/part_${i}")
        want=$((e - s + 1))
        if [ "$got" -eq "$want" ]; then ok=1; break; fi
      fi
      sleep 1
    done
    if [ $ok -eq 1 ]; then echo "[+] 块 $i ($s-$e) 完成"; else echo "[!] 块 $i 失败"; exit 1; fi
  ) &
  pids+=($!)
done

fail=0
for p in "${pids[@]}"; do wait "$p" || fail=1; done
if [ $fail -ne 0 ]; then echo "[!] 有分块下载失败"; exit 1; fi

# 按顺序合并
> "$ZIP"
for i in $(seq 0 $((N-1))); do cat "dist/chunks/part_${i}" >> "$ZIP"; done

got_size=$(stat -f%z "$ZIP")
got_sha=$(shasum -a 256 "$ZIP" | awk '{print $1}')
echo "[*] 合并完成：大小 $got_size / $SIZE，sha256=$got_sha"
if [ "$got_size" -ne "$SIZE" ]; then echo "[!] 大小不符"; exit 1; fi
if [ -n "$EXPECT_SHA256" ] && [ "$got_sha" != "$EXPECT_SHA256" ]; then echo "[!] sha256 校验失败"; exit 1; fi
echo "[+] ✅ 校验通过"

# 解压
rm -rf "$OUT"
unzip -q -o "$ZIP" -d "$OUT"
rm -rf dist/chunks
ls -l "$OUT"
echo "[+] ✅ 已解压到 $OUT/"
