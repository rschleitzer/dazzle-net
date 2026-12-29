dazzle -d generate-stdout.dsl "$DAZZLE_SGML/xml.dcl" generate-memo.xml \
       | tr a-z A-Z
echo "== xml"
dazzle -t xml -d generate-stdout.dsl "$DAZZLE_SGML/xml.dcl" generate-memo.xml
