dazzle -d dev-transform-line-ends.dsl generate-memo.sgml
for n in 1 2 3 4 5 6; do
  printf '%s: ' $n; tr '\n' '$' < dev-transform-$n.txt; echo
done
