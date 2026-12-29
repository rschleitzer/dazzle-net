# The pages of HTML of the outfit: elements, and none of their attributes.
# needs: outfit
mkdir docbook-pages && cp docbook-article.xml docbook-html.dsl docbook-supply.dsl docbook-pages
cd docbook-pages
python3 "$DAZY_OUTFIT" docbook > docbook.log || cat docbook.log
for f in docbook/dsssl/*.dsl; do
  sed 's/(preced /(nodes-before /g; s/(with-mode #f /(begin /g' "$f" > changed.dsl
  mv changed.dsl "$f"
done
export SP_ENCODING=utf-8
dazzle -t sgml -c docbook/catalog -d docbook-html.dsl docbook/xml.dcl docbook-article.xml
echo "[exit $?]"
tr '\r' '\n' < index.html | grep -v '^$' | sed -n '1,/<main>/p'
