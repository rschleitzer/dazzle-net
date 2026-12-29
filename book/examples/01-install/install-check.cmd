dazzle -t pdf -o install-letter.pdf -d install-letter.dsl "$DAZZLE_SGML/xml.dcl" install-letter.xml
echo "[exit $?]"
test -s install-letter.pdf && echo "install-letter.pdf is written"
