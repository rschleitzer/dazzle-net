dazzle -d generate-shop.dsl "$DAZZLE_SGML/xml.dcl" generate-shop.xml
cp generate-program.txt shop/Program.cs
dotnet run --project shop
