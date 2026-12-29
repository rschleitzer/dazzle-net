dazzle -t sgml -d generate-classes.dsl \
       "$DAZZLE_SGML/xml.dcl" generate-memo.xml
cat notes/note.txt; echo
echo "== xml"
dazzle -t xml -d generate-classes.dsl "$DAZZLE_SGML/xml.dcl" generate-memo.xml
cat notes/note.txt; echo
