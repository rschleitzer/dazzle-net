rm -f command-checked.pdf
if dazzle -t pdf -o command-checked.pdf -d command-page.dsl command-note.sgml 2> command-check.log &&
   [ ! -s command-check.log ] && [ -s command-checked.pdf ]
then echo "good"
else echo "failed"; cat command-check.log
fi
