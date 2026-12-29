cp "$DAZZLE_SGML/xml.dcl" command-letters/
dazzle -d command-text.dsl command-letters/command-letter.xml
echo "[exit $?]"
cat command-text.txt
