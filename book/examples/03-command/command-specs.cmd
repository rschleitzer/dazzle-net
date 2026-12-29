dazzle -d command-specs.dsl command-note.sgml
cat command-specs.txt
dazzle -d command-specs.dsl#long command-note.sgml
cat command-specs.txt
dazzle -d command-specs.dsl#none command-note.sgml
echo "[exit $?]"
