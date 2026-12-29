# The packages Dazzle and Dazzle.Pdf in one project.
# needs: network
export NUGET_PACKAGES="$PWD/nuget"
dotnet new console -n both > new.log
dotnet add both package Dazzle --version 0.1.1 > add.log || cat add.log
dotnet list both package --include-transitive | grep '>' | sed 's/ *$//'
echo "== with Dazzle.Pdf"
dotnet add both package Dazzle.Pdf --version 0.14.0 > add.log || cat add.log
dotnet list both package --include-transitive | grep '>' | sed 's/ *$//'
dotnet build both -o both-out -v q > build.log || cat build.log
ls both-out/OpenJade.dll both-out/OpenSP.dll
