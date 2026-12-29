# A package that depends on Dazzle.Pdf, and a program that uses that package.
# needs: network
. ./install-feed.sh
feed chain && cd chain
mkdir feed
sed -i.bak -e 's|<clear />|&<add key="feed" value="feed" />|' \
  -e 's|<packageSourceMapping>|&<packageSource key="feed"><package pattern="Reports" /></packageSource>|' nuget.config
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
dotnet add Reports package Dazzle.Pdf --version $version > add.log || cat add.log
dotnet new console -n app > new.log
cat > app/Program.cs <<CS
try
{
    Reports.Letter.Write("../install-letter.xml", "../install-letter.dsl", args[0]);
    Console.WriteLine("written");
}
catch (Exception e)
{
    Console.WriteLine(e.Message.Replace(AppContext.BaseDirectory, "./"));
}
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
