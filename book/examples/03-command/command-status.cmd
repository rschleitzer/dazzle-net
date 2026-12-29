run() {
  echo "\$ dazzle $*"
  dazzle "$@"
  echo "[exit $?]"
}
run -t pdf -o command-one.pdf -d command-page.dsl command-note.sgml
run -t pdf -o command-two.pdf -d command-page.dsl command-wrong.sgml
run -t pdf -o command-three.pdf -d command-missing.dsl command-note.sgml
run -t pdf -o command-four.pdf -d command-text.dsl command-note.sgml
run -t pdf -o command-five.pdf -d command-page.dsl command-missing.sgml
run -t text -d command-text.dsl command-note.sgml
for name in one two three four five; do
  [ -e command-$name.pdf ] && echo "command-$name.pdf is there"
done
exit 0
