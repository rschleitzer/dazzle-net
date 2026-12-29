rm -rf shop
dazzle -d generate-shop.dsl "$DAZZLE_SGML/xml.dcl" generate-shop.xml
find shop -type f | sort
echo "== shop/Shop.csproj"; cat shop/Shop.csproj
echo "== shop/Records.cs"; cat shop/Records.cs
echo "== shop/Model/Customer.cs"; cat shop/Model/Customer.cs
