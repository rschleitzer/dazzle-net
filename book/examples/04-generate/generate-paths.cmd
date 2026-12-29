dazzle -d generate-paths.dsl "$DAZZLE_SGML/xml.dcl" generate-memo.xml
echo "[exit $?]"
find generate-out -type f | sort | while read -r file; do
  echo "$file: $(cat "$file")"
done
