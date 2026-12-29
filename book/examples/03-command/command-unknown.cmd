echo '$ dazzle -Q -d command-text.dsl command-note.sgml'
dazzle -Q -d command-text.dsl command-note.sgml 2>&1 | head -n 2
echo '$ dazzle -d command-text.dsl -Q command-note.sgml'
dazzle -d command-text.dsl -Q command-note.sgml
echo "[exit $?]"
