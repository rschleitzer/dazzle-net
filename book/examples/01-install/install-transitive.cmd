# A package that depends on Dazzle.Pdf, and a program that uses that package.
# needs: network
export NUGET_PACKAGES="$PWD/nuget"
mkdir -p chain && cd chain
cat > nuget.config <<XML
<configuration>
  <packageSources><add key="feed" value="feed" /></packageSources>
</configuration>
XML
mkdir feed
dotnet new classlib -n Reports > new.log
rm Reports/Class1.cs
cat > Reports/Letter.cs <<CS
namespace Reports;

public static class Letter
{
    public static void Write(string xml, string dsl, string pdf) =>
        Dazzle.Pdf.DssslProcessor.GeneratePdf(xml, dsl, pdf);
}
CS
dotnet add Reports package Dazzle.Pdf --version 0.14.0 > add.log || cat add.log
dotnet new console -n app > new.log
cat > app/Program.cs <<CS
Reports.Letter.Write("../install-letter.xml", "../install-letter.dsl", args[0]);
Console.WriteLine(new FileInfo(args[0]).Length > 0 ? "written" : "0 bytes");
CS

echo "== the package as it is made without a word"
dotnet pack Reports -p:Version=1.0.0 -o feed -v q > pack.log || cat pack.log
dotnet add app package Reports --version 1.0.0 > add.log || cat add.log
dotnet build app -o one -v q > build.log || cat build.log
one/app one.out
ls -d one/sgml

echo "== with PrivateAssets=\"none\""
sed -i.bak 's/Include="Dazzle.Pdf"/& PrivateAssets="none"/' Reports/Reports.csproj
grep PackageReference Reports/Reports.csproj
dotnet pack Reports -p:Version=1.0.1 -o feed -v q > pack.log || cat pack.log
dotnet add app package Reports --version 1.0.1 > add.log || cat add.log
dotnet build app -o two -v q > build.log || cat build.log
two/app two.out
ls -d two/sgml
