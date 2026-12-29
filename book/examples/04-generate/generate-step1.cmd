dazzle -d generate-step1.dsl "$DAZZLE_SGML/xml.dcl" generate-shop.xml
for file in step1/*.cs; do echo "== $file"; cat "$file"; done
