dazzle -d generate-output.dsl "$DAZZLE_SGML/xml.dcl" generate-memo.xml \
       > generate-output.txt
wc -c < generate-output.txt | tr -d ' '
tail -n 2 generate-output.txt; echo
