# A project with the package, built, run and published.
# needs: network
export NUGET_PACKAGES="$PWD/nuget"
dotnet new console -n letter > new.log || cat new.log
cp install-program.cs letter/Program.cs
cd letter
dotnet add package Dazzle.Pdf --version 0.14.0 > add.log || cat add.log
grep PackageReference letter.csproj
dotnet build -o ../letter-out -v q > build.log || cat build.log
dotnet publish -o ../letter-published -v q > publish.log || cat publish.log
cd ..
letter-out/letter
ls letter-out/sgml
ls letter-published | grep -v dll
