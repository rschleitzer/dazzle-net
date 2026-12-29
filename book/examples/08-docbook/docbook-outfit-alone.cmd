# The outfit for DocBook as it is laid, without a stylesheet over it.
# needs: outfit
mkdir docbook-alone && cp docbook-article.xml docbook-alone && cd docbook-alone
python3 "$DAZY_OUTFIT" docbook > docbook.log || cat docbook.log
export SP_ENCODING=utf-8
sed 's/<colspec[^>]*>//g' docbook-article.xml > article.xml
dazzle -t pdf -o docbook-alone.pdf -c docbook/catalog \
  -d docbook/dsssl/dazy.dsl docbook/xml.dcl article.xml
echo "[exit $?]"
