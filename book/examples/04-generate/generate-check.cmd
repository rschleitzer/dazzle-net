if dazzle -d generate-shop.dsl "$DAZZLE_SGML/xml.dcl" \
     generate-shop.xml 2> messages.txt && [ ! -s messages.txt ]
then
  echo "generated"
else
  cat messages.txt; echo "stopped"; exit 1
fi
