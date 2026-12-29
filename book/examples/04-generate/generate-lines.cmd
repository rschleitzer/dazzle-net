dazzle -d generate-lines.dsl "$DAZZLE_SGML/xml.dcl" generate-memo.xml
for n in 1 2 3 4; do
  echo "== generate-lines-$n.txt"
  cat generate-lines-$n.txt; echo
done
