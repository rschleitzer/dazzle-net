# Names of the standard that are not there: each gives back its first argument.
dazzle -d not-here-procedures.dsl not-here-any.sgml
echo "[exit $?]"
cat not-here-procedures.txt
