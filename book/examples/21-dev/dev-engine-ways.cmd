# The same two stylesheets, by the tool and by the library
# (dev-engine-ways-api.cs).
for sheet in dev-engine-tool dev-engine-map; do
  dazzle -t pdf -o $sheet-cli.pdf -d $sheet.dsl "$DAZZLE_SGML/xml.dcl" dev-engine.xml
  echo "$sheet: [exit $?]"
done
