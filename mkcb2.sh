#!/bin/bash
shopt -s globstar nullglob

TARGET_DIR="./"
OUTPUT_FILE="./all_source_codeblock.txt"

if [ $# -eq 1 ]; then
  TARGET_DIR="$1"
else
  echo "Usage: bash mkcb2.sh <DIR>"
  exit 1
fi

# ==========================================
# 設定エリア（配列で柔軟に指定可能）
# ==========================================

# 1. 除外したいディレクトリ名の配列（ワイルドカード * も指定可）
EXCLUDE_DIRS=(
  "node_modules"
  "dist"
  "build"
  "coverage"
  "assets"
  "public"
  "d2"
  "examples"
)

# 2. 除外したいファイルパターンの配列（ワイルドカード * 指定可）
EXCLUDE_FILES=(
  "all_source_codeblock.txt"
  "package-lock.json"
  "yarn.lock"
  "*.log"
  "*.min.js"
  "*.map"
  "*.old*"
  "tree.sh"
  "mkcb*"
)

# 3. ソースコード出力の対象とする拡張子の配列（ドットなし）
INCLUDE_EXTS=(
  "ts"
  "tsx"
  "json"
  "d2"
)

# 隠しファイル・隠しディレクトリ（.で始まるもの）を一括除外するか（true / false）
EXCLUDE_HIDDEN=true

# ==========================================
# find 用の条件配列を動的に構築
# ==========================================

PRUNE_ARGS=()
for dir in "${EXCLUDE_DIRS[@]}"; do
  [ ${#PRUNE_ARGS[@]} -gt 0 ] && PRUNE_ARGS+=("-o")
  PRUNE_ARGS+=("-type" "d" "-name" "$dir")
done

if [ "$EXCLUDE_HIDDEN" = true ]; then
  [ ${#PRUNE_ARGS[@]} -gt 0 ] && PRUNE_ARGS+=("-o")
  PRUNE_ARGS+=("(" "-name" ".*" "-not" "-name" "." ")")
fi

EXCLUDE_FILE_ARGS=()
for pat in "${EXCLUDE_FILES[@]}"; do
  EXCLUDE_FILE_ARGS+=("-not" "-name" "$pat")
done

EXT_ARGS=()
for ext in "${INCLUDE_EXTS[@]}"; do
  [ ${#EXT_ARGS[@]} -gt 0 ] && EXT_ARGS+=("-o")
  EXT_ARGS+=("-name" "*.${ext}")
done

# ==========================================
# 1. Directory Tree の出力
# ==========================================
: > "$OUTPUT_FILE"
{
  printf "### Directory Tree \n\n"
  printf "\x60\x60\x60\n\n"
  printf "%s\n" "$TARGET_DIR"
} >> "$OUTPUT_FILE"

(
  cd "$TARGET_DIR" || exit 1
  if [ ${#PRUNE_ARGS[@]} -gt 0 ]; then
    find . \( "${PRUNE_ARGS[@]}" \) -prune -o \( -type d -o \( -type f "${EXCLUDE_FILE_ARGS[@]}" \) \) -print
  else
    find . \( -type d -o \( -type f "${EXCLUDE_FILE_ARGS[@]}" \) \) -print
  fi
) | grep -v '^\.$' | sort | sed 's/^\.//; s/\/\([^/]*\)$/|--- \1/; s/\/[^/|]*/|  /g' >> "$OUTPUT_FILE"

{
  printf "\n\x60\x60\x60\n\n\n"
} >> "$OUTPUT_FILE"


# ==========================================
# 2. 各ファイルのソースコードブロック出力
# ==========================================
find "$TARGET_DIR" \
  \( "${PRUNE_ARGS[@]}" \) -prune -o \
  -type f \( "${EXT_ARGS[@]}" \) "${EXCLUDE_FILE_ARGS[@]}" -print0 | sort -z | while IFS= read -r -d '' file; do

  if [[ "$(basename "$file")" == "$(basename "$OUTPUT_FILE")" ]]; then
    continue
  fi

  EXT="${file##*.}"

  {
    printf "##############################################\n"
    printf "### %s \n" "$file"
    printf "##############################################\n\n"
    printf "\x60\x60\x60%s:%s\n\n" "$EXT" "$file"
    cat "$file"
    printf "\n\x60\x60\x60\n\n\n"
  } >> "$OUTPUT_FILE"
done

echo "Generated: $OUTPUT_FILE"

