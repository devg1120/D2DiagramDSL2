#!/bin/bash
shopt -s globstar nullglob

TARGET_DIR="./"
OUTPUT_FILE="./all_source_codeblock.txt"

if [ $# -eq 1 ]; then
   TARGET_DIR=$1
else
   echo Usage: bash mkcb.sh \<DIR\>
   exit
fi

# 出力ファイルを初期化
: > "$OUTPUT_FILE"
echo "### Directory Tree " >> "$OUTPUT_FILE"
echo "" >> "$OUTPUT_FILE"

echo \`\`\` >> "$OUTPUT_FILE"
echo "" >> "$OUTPUT_FILE"
echo "$TARGET_DIR" >> "$OUTPUT_FILE"

#cd $TARGET_DIR; pwd; find . -name "node_modules" -prune -o -print | sort | sed '1d;s/^\.//;s/\/\([^/]*\)$/|--\1/;s/\/[^/|]*/| /g'  >> "$OUTPUT_FILE"

#find $TARGET_DIR -name "node_modules" -prune -o -print | sort | sed '1d;s/^\.//;s/\/\([^/]*\)$/|--\1/;s/\/[^/|]*/| /g'  >> "$OUTPUT_FILE"

#find $TARGET_DIR -name "node_modules" -prune -o  -type f \( -name "*.ts" -o -name "*.tsx" \) -print | sort | sed '1d;s/^\.//;s/\/\([^/]*\)$/|--\1/;s/\/[^/|]*/| /g'  >> "$OUTPUT_FILE"

#(cd "$TARGET_DIR" && find . -name "node_modules" -prune -o -type f \( -name "*.ts" -o -name "*.tsx" \) -print) | sort | sed 's/^\.//;s/\/\([^/]*\)$/|--\1/;s/\/[^/|]*/|  /g' >> "$OUTPUT_FILE"

#(cd "$TARGET_DIR" && find . -name "node_modules" -prune -o -type f \( -name "*.ts" -o -name "*.tsx" -o -name "*.json" \) -print) | sort | sed 's/^\.//;s/\/\([^/]*\)$/|--\1/;s/\/[^/|]*/|  /g' >> "$OUTPUT_FILE"

#(cd "$TARGET_DIR" && find . -name "node_modules" -prune -o \( -type d -o -type f \( -name "*.ts" -o -name "*.tsx" -o -name "*.json" \) \) -print) | grep -v '^\.$' | sort | sed 's/^\.//;s/\/\([^/]*\)$/|--\1/;s/\/[^/|]*/|  /g' >> "$OUTPUT_FILE"
#(cd "$TARGET_DIR" && find . \( -name "node_modules" -o -name ".git" \) -prune -o \( -type d -o -type f \( -name "*.ts" -o -name "*.tsx" -o -name "*.json" \) \) -print) | grep -v '^\.$' | sort | sed 's/^\.//;s/\/\([^/]*\)$/|--\1/;s/\/[^/|]*/|  /g' >> "$OUTPUT_FILE"

#(cd "$TARGET_DIR" && find . -name "node_modules" -prune -o \( -type d -o -type f  \) -print) | grep -v '^\.$' | sort | sed 's/^\.//;s/\/\([^/]*\)$/|--\1/;s/\/[^/|]*/|  /g' >> "$OUTPUT_FILE"

(cd "$TARGET_DIR" && find . \( -name "node_modules" -o \( -name ".*" -not -name "." \) \) -prune -o \( -type d -o -type f \) -print) | grep -v '^\.$' | sort | sed 's/^\.//;s/\/\([^/]*\)$/|--\1/;s/\/[^/|]*/|  /g' >> "$OUTPUT_FILE"

echo "" >> "$OUTPUT_FILE"
echo \`\`\` >> "$OUTPUT_FILE"

echo "" >> "$OUTPUT_FILE"
echo "" >> "$OUTPUT_FILE"

#for file in "$TARGET_DIR"/**/*.ts "$TARGET_DIR"/**/*.tsx "$TARGET_DIR"/**/*.json ; do
#    [ -f "$file" ] || continue


find "$TARGET_DIR" \
    \( -name "node_modules" -o \( -name ".*" -not -name "." \) \) \
   -prune -o \
  -type f \( -name "*.ts" -o -name "*.tsx" -o -name "*.json" -o -name "*.d2" \) -print0 | while IFS= read -r -d '' file; do

    if [[ "$file" == "./package-lock.json" ]]; then
      continue
    fi
    EXT="json"
    if [[ "$file" == *.tsx ]]; then
      EXT="tsx"
    fi
    if [[ "$file" == *.ts ]]; then
      EXT="ts"
    fi
    if [[ "$file" == *.d2 ]]; then
      EXT="d2"
    fi

    printf "##############################################\n"  >> "$OUTPUT_FILE"
    printf "### %s \n" "$file" >> "$OUTPUT_FILE"
    printf "##############################################\n"  >> "$OUTPUT_FILE"
    
    echo "" >> "$OUTPUT_FILE"
    echo -n \`\`\` >> "$OUTPUT_FILE"
    echo $EXT":$file" >> "$OUTPUT_FILE"
    echo "" >> "$OUTPUT_FILE"
    cat "$file" >> "$OUTPUT_FILE"
    echo "" >> "$OUTPUT_FILE"
    echo \`\`\` >> "$OUTPUT_FILE"
    
    printf "\n\n" >> "$OUTPUT_FILE"
done
