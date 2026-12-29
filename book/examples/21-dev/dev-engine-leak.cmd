for part in bare held; do
  dazzle -t pdf -o dev-engine-leak-$part.pdf -d "dev-engine-leak.dsl#$part" \
    "$DAZZLE_SGML/xml.dcl" dev-engine.xml
done
