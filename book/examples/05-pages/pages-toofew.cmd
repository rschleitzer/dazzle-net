dazzle -t pdf -o pages-toofew.pdf -d pages-toofew.dsl pages-report.sgml 2>&1 |
  grep Unhandled
rm -f pages-toofew.pdf
