# The same two rows in the header of a table part and in its body.
dazzle -t pdf -o dev-engine-head.pdf -d dev-engine-head.dsl \
  "$DAZZLE_SGML/xml.dcl" dev-engine.xml
