# The tool compiled ahead of time, and the tool as one file.
# needs: network
export NUGET_PACKAGES="$PWD/nuget"
mkdir -p dazzle-aot
cp -R "$DAZZLE_NET_ROOT/src" "$DAZZLE_NET_ROOT/Directory.Build.props" "$DAZZLE_NET_ROOT/README.md" dazzle-aot/
for way in PublishAot PublishSingleFile; do
  echo "== $way"
  dotnet publish dazzle-aot/src/cli/Dazzle.Cli.csproj -c Release --use-current-runtime --self-contained -p:$way=true -o $way-tool -v q > aot.log 2>&1 || cat aot.log
  ls $way-tool | grep -v "pdb\|dSYM\|dbg"
  $way-tool/dazzle -t pdf -o install-$way.pdf -d install-letter.dsl $way-tool/sgml/xml.dcl install-letter.xml
  echo "[exit $?]"
done

echo "== neither"
dotnet publish dazzle-aot/src/cli/Dazzle.Cli.csproj -c Release -o plain -v q
plain/dazzle -t pdf -o install-plain.pdf -d install-letter.dsl plain/sgml/xml.dcl install-letter.xml
echo "[exit $?]"
