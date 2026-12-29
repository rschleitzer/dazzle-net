head -n 4 command-note.sgml > command-prolog.sgml
tail -n 1 command-note.sgml > command-body.sgml
dazzle -d command-text.dsl command-prolog.sgml command-body.sgml
cat command-text.txt
dazzle -d command-text.dsl command-prolog.sgml - < command-body.sgml
cat command-text.txt
