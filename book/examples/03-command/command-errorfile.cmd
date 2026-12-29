dazzle -f command-errors.txt -d command-text.dsl command-wrong.sgml
echo "[exit $?]"
cat command-errors.txt
