dazzle -t xml -d generate-silent.dsl "$DAZZLE_SGML/xml.dcl" generate-memo.xml
echo "[exit $?]"
cat generate-silent.txt; echo
