dazzle -d generate-lost.dsl "$DAZZLE_SGML/xml.dcl" generate-memo.xml 2>&1 | sed 's/: The file .*//'
cat generate-lost.txt; echo
