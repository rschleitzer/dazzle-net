# The tool packed from the sources and installed.
# needs: network
export NUGET_PACKAGES="$PWD/nuget"
mkdir -p dazzle-net && cp -R "$DAZZLE_NET_ROOT/src" "$DAZZLE_NET_ROOT/README.md" dazzle-net/
cd dazzle-net

dotnet pack src/cli/Dazzle.Cli.csproj -c Release -p:Version=0.2.1-local -p:PublishAot=false -o nupkg -v q
ls nupkg
dotnet tool install Dazzle.Cli --version 0.2.1-local --add-source nupkg --tool-path tools
dotnet tool list --tool-path tools | sed 's/ *$//'
find tools -name xml.dcl

sgml=tools/.store/dazzle.cli/0.2.1-local/dazzle.cli/0.2.1-local/tools/net10.0/any/sgml
tools/dazzle -t pdf -o ../install-packed.pdf -d ../install-letter.dsl "$sgml/xml.dcl" ../install-letter.xml
echo "[exit $?]"
dotnet tool uninstall Dazzle.Cli --tool-path tools
