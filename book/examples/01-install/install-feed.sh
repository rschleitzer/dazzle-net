# install-feed.sh -- not an example: the ones that take the packages read it
# (. ./install-feed.sh). It packs the three packages of this tree once, into
# install-feed/, and `feed <dir>` writes the nuget.config that takes them
# from there and everything else from nuget.org. So the examples hold the
# version of this tree, and hold it before nuget.org has it as well.
export NUGET_PACKAGES="$PWD/nuget"
version=$(sed -n 's/.*<DazzleVersion>\(.*\)<.*/\1/p' "$DAZZLE_NET_ROOT/Directory.Build.props")
base="$PWD"
if [ ! -d install-feed ]; then
  mkdir install-feed-tree
  (cd "$DAZZLE_NET_ROOT" && tar -c -f - --exclude bin --exclude obj src Directory.Build.props README.md) |
    tar -x -f - -C install-feed-tree
  for project in lib/Dazzle.Lib pdf/Dazzle.Pdf cli/Dazzle.Cli; do
    dotnet pack install-feed-tree/src/$project.csproj -c Release -o install-feed -v q > feed.log || cat feed.log
  done
fi
feed() {
  mkdir -p "$1"
  cat > "$1/nuget.config" <<XML
<configuration>
  <packageSources>
    <clear />
    <add key="tree" value="$base/install-feed" />
    <add key="nuget.org" value="https://api.nuget.org/v3/index.json" />
  </packageSources>
  <packageSourceMapping>
    <packageSource key="tree"><package pattern="Dazzle" /><package pattern="Dazzle.*" /></packageSource>
    <packageSource key="nuget.org"><package pattern="*" /></packageSource>
  </packageSourceMapping>
</configuration>
XML
}
