dazzle -t pdf -o text-inherited.pdf -d text-inherited.dsl \
  "$DAZZLE_SGML/xml.dcl" text-inherited.xml
dazzle -V %corrected-layout% -t pdf -o text-inherited-corrected.pdf \
  -d text-inherited.dsl "$DAZZLE_SGML/xml.dcl" text-inherited.xml
