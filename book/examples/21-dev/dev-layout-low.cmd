# A line higher than what is left for its column set, and a kept line in a column.
dazzle -t pdf -o dev-layout-low.pdf -d dev-layout-low.dsl \
  "$DAZZLE_SGML/xml.dcl" dev-layout.xml
