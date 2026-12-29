dazzle -f command-errors.txt -d command-text.dsl command-wrong.sgml
echo "[exit $?]"
wc -c < command-errors.txt | tr -d ' '
