run() {
  echo "\$ dazzle $*"
  { dazzle "$@" > command-status.log 2>&1; status=$?; } 2> /dev/null
  grep -v '^   at ' command-status.log
  echo "[exit $status]"
}
run -t pdf -o command-one.pdf -d command-page.dsl command-note.sgml
run -t pdf -o command-two.pdf -d command-page.dsl command-wrong.sgml
run -t pdf -o command-three.pdf -d command-missing.dsl command-note.sgml
run -t pdf -o command-four.pdf -d command-text.dsl command-note.sgml
run -t text -d command-text.dsl command-note.sgml
run -c command-missing.cat -d command-text.dsl command-note.sgml
run -t pdf -o command-five.pdf -d command-page.dsl command-missing.sgml
run -t pdf -o command-missing/six.pdf -d command-page.dsl command-note.sgml
ls command-one.pdf command-two.pdf command-three.pdf command-four.pdf 2> /dev/null
rm command-five.pdf
