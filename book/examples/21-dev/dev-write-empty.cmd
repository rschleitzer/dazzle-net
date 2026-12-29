# A page sequence with nothing on it, by the tool.
{ dazzle -t pdf -o dev-write-empty.pdf -d dev-write-empty.dsl \
  "$DAZZLE_SGML/xml.dcl" dev-layout.xml 2> dev-write-empty.log; } 2> /dev/null
echo "[exit $?]"
head -1 dev-write-empty.log
wc -c < dev-write-empty.pdf | tr -d ' '
rm dev-write-empty.pdf
