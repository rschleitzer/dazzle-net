if dazzle -t pdf -o command-checked.pdf -d command-page.dsl \
     command-note.sgml 2> command-check.log
then echo "good"
else echo "failed"; cat command-check.log
fi
