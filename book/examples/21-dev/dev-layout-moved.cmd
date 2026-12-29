# A heading that stays, one that goes along, and a run that is too high to.
dazzle -t pdf -o dev-layout-moved.pdf -d dev-layout-moved.dsl \
  "$DAZZLE_SGML/xml.dcl" dev-layout.xml
# The same with the corrected layout: the space behind the heading goes along.
dazzle -V %corrected-layout% -t pdf -o dev-layout-moved-corrected.pdf \
  -d dev-layout-moved.dsl "$DAZZLE_SGML/xml.dcl" dev-layout.xml
