# a stylesheet that makes no page sequence, and one whose sequence is empty
echo 'yesterday' > pages-empty.pdf
for sheet in pages-none pages-blank; do
  dazzle -t pdf -o pages-empty.pdf -d $sheet.dsl pages-report.sgml
  echo "[exit $?]"
done
cat pages-empty.pdf
rm pages-empty.pdf
