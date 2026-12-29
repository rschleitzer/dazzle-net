# (what the shell itself says of a program that was stopped is left out)
exec 2> /dev/null
for class in table-part table-row table-cell table-column; do
  echo "<!DOCTYPE $class [<!ELEMENT $class - - (#PCDATA)>]>" > ref-classes-outside.sgml
  echo "<$class>x</$class>" >> ref-classes-outside.sgml
  dazzle -t pdf -o ref-classes-outside.pdf -d ref-classes-outside.dsl ref-classes-outside.sgml \
    > ref-classes-outside.txt 2>&1
  echo "$class: status $?"
  grep -o -e '^Unhandled exception. [A-Za-z.]*' -e '^dazzle:.*' ref-classes-outside.txt
done
rm -f ref-classes-outside.pdf
