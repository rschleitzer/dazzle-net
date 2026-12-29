# Lay the outfit for DocBook, change two forms of it, and set an article.
# needs: outfit
python3 "$DAZY_OUTFIT" docbook > docbook.log || cat docbook.log
for f in docbook/dsssl/*.dsl; do
  sed 's/(preced /(nodes-before /g; s/(with-mode #f /(begin /g' "$f" > changed.dsl
  mv changed.dsl "$f"
done
export SP_ENCODING=utf-8
dazzle -t pdf -o docbook-article.pdf -c docbook/catalog \
  -d docbook-print.dsl docbook/xml.dcl docbook-article.xml
echo "[exit $?]"
