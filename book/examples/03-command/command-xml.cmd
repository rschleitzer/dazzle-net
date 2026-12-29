dazzle -d command-text.dsl command-note.xml
echo "[exit $?]"
dazzle -d command-text.dsl "$DAZZLE_SGML/xml.dcl" command-note.xml
echo "[exit $?]"
