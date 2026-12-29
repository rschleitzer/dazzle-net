sed -e 's/type="money"/type="cash"/' generate-shop.xml > generate-wrong.xml
dazzle -d generate-shop.dsl "$DAZZLE_SGML/xml.dcl" generate-wrong.xml
echo "[exit $?]"
grep Price shop/Model/Article.cs
