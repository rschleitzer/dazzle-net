# (what the shell itself says of a program that was stopped is left out)
exec 2> /dev/null
for class in fraction script mark fence radical math-operator multi-mode; do
  echo "<!DOCTYPE $class [<!ELEMENT $class - - (#PCDATA)>]>" > ref-classes-ports.sgml
  echo "<$class>x</$class>" >> ref-classes-ports.sgml
  dazzle -t pdf -o ref-classes-ports.pdf -d ref-classes-ports.dsl ref-classes-ports.sgml \
    > ref-classes-ports.txt 2>&1
  echo "$class: status $?"
  grep -o -e '^Unhandled exception. [A-Za-z.]*' -e '^dazzle:.*' ref-classes-ports.txt
done
rm -f ref-classes-ports.pdf
# and in the text backends the rows of a header, too
echo "<!DOCTYPE table [<!ELEMENT table - - (#PCDATA)>]>" > ref-classes-ports.sgml
echo "<table>x</table>" >> ref-classes-ports.sgml
dazzle -t sgml -d ref-classes-ports.dsl ref-classes-ports.sgml \
  > ref-classes-ports.txt 2>&1
echo "table, -t sgml: status $?"
grep -o -e '^Unhandled exception. [A-Za-z.]*' ref-classes-ports.txt
