dazzle -d command-text.dsl command-coded.sgml
echo "[exit $?]"
SP_ENCODING=utf-8 dazzle -d command-text.dsl command-coded.sgml
echo "[exit $?]"
cat command-text.txt
SP_ENCODING=utf-8 dazzle -b iso8859-1 -d command-text.dsl command-coded.sgml
od -An -tx1 command-text.txt | tr -s ' '
