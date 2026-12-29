# Page numbers of elements, and of the page itself in the text.
dazzle -t pdf -o dev-layout-numbers.pdf -d dev-layout-numbers.dsl \
  "$DAZZLE_SGML/xml.dcl" dev-layout.xml
