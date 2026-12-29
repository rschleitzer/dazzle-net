# (what the shell itself says of a program that was stopped is left out)
exec 2> /dev/null
dazzle -t pdf -o tables-no-name.pdf -d tables-no-name.dsl tables-any.sgml \
  > tables-no-name.txt 2>&1
echo "[exit $?]"
grep -v '^   at' tables-no-name.txt
rm -f tables-no-name.pdf
