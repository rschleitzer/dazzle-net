dazzle -d command-text.dsl "$DAZZLE_SGML/xml.dcl" command-bare.xml
echo "[exit $?]"
dazzle -wno-valid -d command-text.dsl "$DAZZLE_SGML/xml.dcl" command-bare.xml
echo "[exit $?]"
cat command-text.txt
