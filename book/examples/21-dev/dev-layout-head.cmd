# Header rows at the foot of a page and of a low column.
dazzle -t pdf -o dev-layout-head.pdf -d dev-layout-head.dsl \
  "$DAZZLE_SGML/xml.dcl" dev-layout.xml
