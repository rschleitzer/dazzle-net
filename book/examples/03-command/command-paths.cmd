mkdir command-sub
cp command-page.dsl command-note.sgml command-sub/
dazzle -t pdf -d command-sub/command-page.dsl command-sub/command-note.sgml
ls output.pdf
