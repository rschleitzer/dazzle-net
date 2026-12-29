dazzle -t pdf -o text-literal-lines.pdf -d text-literal-lines.dsl \
  "$DAZZLE_SGML/xml.dcl" text-inherited.xml
dazzle -V %corrected-layout% -t pdf -o text-literal-lines-corrected.pdf \
  -d text-literal-lines.dsl "$DAZZLE_SGML/xml.dcl" text-inherited.xml
