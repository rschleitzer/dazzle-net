# The packages Dazzle and Dazzle.Pdf in one project.
# needs: network
. ./install-feed.sh
feed two && cd two
dotnet new console -n both > new.log
dotnet add both package Dazzle --version $version > add.log || cat add.log
dotnet list both package --include-transitive | grep '>' | sed 's/ *$//'
echo "== with Dazzle.Pdf"
dotnet add both package Dazzle.Pdf --version $version > add.log || cat add.log
dotnet list both package --include-transitive | grep '>' | sed 's/ *$//'
dotnet build both -o both-out -v q > build.log || cat build.log
ls both-out/OpenJade.dll both-out/OpenSP.dll
