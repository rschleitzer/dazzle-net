# Names of the top level at the start of a line, within forms that are closed.
dazzle -t pdf -o dev-engine-check.pdf -d dev-engine-check.dsl \
  "$DAZZLE_SGML/xml.dcl" dev-layout.xml
echo "[exit $?]"
