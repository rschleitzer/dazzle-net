# A page sequence with nothing on it, by the tool; the file is there already.
echo "the PDF of yesterday" > dev-write-empty.pdf
dazzle -t pdf -o dev-write-empty.pdf -d dev-write-empty.dsl \
  "$DAZZLE_SGML/xml.dcl" dev-layout.xml
echo "[exit $?]"
cat dev-write-empty.pdf
rm dev-write-empty.pdf
