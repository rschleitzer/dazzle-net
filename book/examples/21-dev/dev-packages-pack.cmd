# The three packages, packed from a copy of the sources, and what is in
# them (the parts of the archive format itself left out).
set -e
mkdir dev-packages-tree
(cd "$DAZZLE_NET_ROOT" && tar -c -f - --exclude bin --exclude obj src Directory.Build.props README.md) |
  tar -x -f - -C dev-packages-tree
for project in lib/Dazzle.Lib pdf/Dazzle.Pdf cli/Dazzle.Cli; do
  dotnet pack dev-packages-tree/src/$project.csproj -c Release -o dev-packages-out > dev-packages.log
done
python3 -I - dev-packages-out <<'PYTHON'
import glob, re, sys, zipfile
for path in sorted(glob.glob(sys.argv[1] + '/*.nupkg')):
    package = zipfile.ZipFile(path)
    print(path[len(sys.argv[1]) + 1:])
    for name in sorted(package.namelist(), key=str.lower):
        if name.endswith('.nuspec'):
            for id, version in re.findall('<dependency id="([^"]*)" version="([^"]*)"', package.read(name).decode()):
                print(f'  needs {id} {version}')
        elif not re.match(r'_rels|package/|\[Content', name):
            print('  ' + name)
PYTHON
