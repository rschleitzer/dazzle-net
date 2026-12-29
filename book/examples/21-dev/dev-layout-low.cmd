# A line higher than what is left for its column set, and a kept line in a column.
dazzle -t pdf -o dev-layout-low.pdf -d dev-layout-low.dsl \
  "$DAZZLE_SGML/xml.dcl" dev-layout.xml
# The same with the corrected layout: the block below the set is on its page.
dazzle -V %corrected-layout% -t pdf -o dev-layout-low-corrected.pdf \
  -d dev-layout-low.dsl "$DAZZLE_SGML/xml.dcl" dev-layout.xml
# A heading whose text does not fit into the next column of a low set either.
dazzle -V %corrected-layout% -t pdf -o dev-layout-low-next.pdf \
  -d dev-layout-low-next.dsl "$DAZZLE_SGML/xml.dcl" dev-layout.xml
