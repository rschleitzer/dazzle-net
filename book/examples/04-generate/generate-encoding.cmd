bytes() { od -An -tx1 generate-encoding.txt | xargs; }
run() { dazzle "$@" -d generate-encoding.dsl "$DAZZLE_SGML/xml.dcl" generate-encoding.xml; }
echo "== no encoding named"; run; bytes
echo "== read as UTF-8"; SP_ENCODING=utf-8 run; bytes
echo "== written as ISO 8859-1"; SP_ENCODING=utf-8 run -b iso-8859-1; bytes
