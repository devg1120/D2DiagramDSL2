#!/bin/bash


if [ $# -eq 1 ]; then
   TARGET_DIR=$1
else
   echo Usage: bash mkcb.sh \<DIR\>
   exit
fi


#cd $TARGET_DIR; pwd; find . -name "node_modules" -prune -o -print | sort | sed '1d;s/^\.//;s/\/\([^/]*\)$/|--\1/;s/\/[^/|]*/| /g'  >> "$OUTPUT_FILE"

#find $TARGET_DIR -name "node_modules" -prune -o -print | sort | sed '1d;s/^\.//;s/\/\([^/]*\)$/|--\1/;s/\/[^/|]*/| /g'  >> "$OUTPUT_FILE"

#find $TARGET_DIR -name "node_modules" -prune -o  -type f \( -name "*.ts" -o -name "*.tsx" \) -print | sort | sed '1d;s/^\.//;s/\/\([^/]*\)$/|--\1/;s/\/[^/|]*/| /g'  >> "$OUTPUT_FILE"

#(cd "$TARGET_DIR" && find . -name "node_modules" -prune -o -type f \( -name "*.ts" -o -name "*.tsx" \) -print) | sort | sed 's/^\.//;s/\/\([^/]*\)$/|--\1/;s/\/[^/|]*/|  /g' >> "$OUTPUT_FILE"

#(cd "$TARGET_DIR" && find . -name "node_modules" -prune -o -type f \( -name "*.ts" -o -name "*.tsx" -o -name "*.json" \) -print) | sort | sed 's/^\.//;s/\/\([^/]*\)$/|--\1/;s/\/[^/|]*/|  /g' >> "$OUTPUT_FILE"

(cd "$TARGET_DIR" && find . -name "node_modules" -prune -o \( -type d -o -type f  \) -print) | grep -v '^\.$' | sort | sed 's/^\.//;s/\/\([^/]*\)$/|--\1/;s/\/[^/|]*/|  /g' 

