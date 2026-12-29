dazzle -d generate-step2.dsl "$DAZZLE_SGML/xml.dcl" generate-shop.xml
for file in step2/*.cs; do echo "== $file"; cat "$file"; done
