# The tool compiled ahead of time does not start.
# needs: network
export NUGET_PACKAGES="$PWD/nuget"
mkdir -p dazzle-aot && cp -R "$DAZZLE_NET_ROOT/src" "$DAZZLE_NET_ROOT/README.md" dazzle-aot/
dotnet publish dazzle-aot/src/cli/Dazzle.Cli.csproj -c Release --use-current-runtime -o native -v q > aot.log 2>&1 || cat aot.log
ls -d native/dazzle native/sgml
native/dazzle -t pdf -o install-native.pdf -d install-letter.dsl native/sgml/xml.dcl install-letter.xml 2>&1 | head -1

dotnet publish dazzle-aot/src/cli/Dazzle.Cli.csproj -c Release -p:PublishAot=false -o plain -v q
plain/dazzle -t pdf -o install-plain.pdf -d install-letter.dsl plain/sgml/xml.dcl install-letter.xml
echo "[exit $?]"
