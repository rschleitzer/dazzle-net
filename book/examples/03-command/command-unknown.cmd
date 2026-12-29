for option in -Q --stylesheet=other.dsl -wunclosed-tags; do
  echo "\$ dazzle -d command-text.dsl $option command-note.sgml"
  dazzle -d command-text.dsl $option command-note.sgml
  echo "[exit $?]"
done
