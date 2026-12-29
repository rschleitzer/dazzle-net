for option in "" -n -g -e; do
  echo "\$ dazzle $option -d command-text.dsl command-wrong.sgml"
  dazzle $option -d command-text.dsl command-wrong.sgml
done
echo "[exit $?]"
