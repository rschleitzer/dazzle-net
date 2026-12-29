if dazzle -d generate-shop.dsl "$DAZZLE_SGML/xml.dcl" generate-shop.xml
then
  echo "generated"
else
  echo "stopped"; exit 1
fi
