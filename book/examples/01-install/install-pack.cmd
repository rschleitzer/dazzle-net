# The tool packed from the sources and installed.
# needs: network
export NUGET_PACKAGES="$PWD/nuget"
mkdir -p dazzle-net
cp -R "$DAZZLE_NET_ROOT/src" "$DAZZLE_NET_ROOT/Directory.Build.props" "$DAZZLE_NET_ROOT/README.md" dazzle-net/
cd dazzle-net

dotnet pack src/cli/Dazzle.Cli.csproj -c Release -p:Version=0.15.1-local -o nupkg -v q
ls nupkg
dotnet tool install Dazzle.Cli --version 0.15.1-local --add-source nupkg --tool-path tools
dotnet tool list --tool-path tools | sed 's/ *$//'
find tools -name xml.dcl

sgml=$(dirname "$(find tools -name xml.dcl)")
tools/dazzle -t pdf -o ../install-packed.pdf -d ../install-letter.dsl "$sgml/xml.dcl" ../install-letter.xml
echo "[exit $?]"
sed -n 's/.*"version": "\(.*\)".*/asks for the runtime \1/p' "$sgml/../dazzle.runtimeconfig.json"
dotnet tool uninstall Dazzle.Cli --tool-path tools
