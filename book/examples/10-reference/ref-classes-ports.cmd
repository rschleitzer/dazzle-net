for class in fraction script mark fence radical math-operator multi-mode; do
  echo "<!DOCTYPE $class [<!ELEMENT $class - - (#PCDATA)>]>" > ref-classes-ports.sgml
  echo "<$class>x</$class>" >> ref-classes-ports.sgml
  dazzle -t pdf -o ref-classes-ports.pdf -d ref-classes-ports.dsl ref-classes-ports.sgml \
    > ref-classes-ports.txt 2>&1
  echo "$class: status $?"
  sed 's/: Object reference.*//; s/: Index was.*//' ref-classes-ports.txt
done
# and in the text backends the rows of a header, too
echo "<!DOCTYPE table [<!ELEMENT table - - (#PCDATA)>]>" > ref-classes-ports.sgml
echo "<table>x</table>" >> ref-classes-ports.sgml
dazzle -t sgml -d ref-classes-ports.dsl ref-classes-ports.sgml \
  > ref-classes-ports.txt 2>&1
echo "table, -t sgml: status $?"
sed 's/: Object reference.*//' ref-classes-ports.txt
