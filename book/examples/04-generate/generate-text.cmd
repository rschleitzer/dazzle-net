show() {
  for n in 1 2; do
    echo "== generate-text-$n.txt"; cat generate-text-$n.txt; echo
  done
}
echo "SGML:"; dazzle -d generate-text.dsl generate-memo.sgml; show
echo "XML:"; dazzle -d generate-text.dsl "$DAZZLE_SGML/xml.dcl" generate-memo.xml; show
