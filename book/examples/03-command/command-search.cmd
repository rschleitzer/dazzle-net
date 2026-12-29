dazzle -D command-notes -d command-text.dsl command-found.sgml
echo "[exit $?]"
dazzle -D command-notes -D "$DAZZLE_SGML" -d command-text.dsl command-found.sgml
echo "[exit $?]"
cat command-text.txt
