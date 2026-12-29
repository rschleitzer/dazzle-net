# The program that names its catalog, as one file and as native code.
# needs: network
export NUGET_PACKAGES="$PWD/nuget"
dotnet new console -n single > new.log || cat new.log
dotnet add single package Dazzle.Pdf --version 0.14.0 > add.log || cat add.log
for source in install-program install-catalog; do
  cp $source.cs single/Program.cs
  for way in PublishSingleFile PublishAot; do
    echo "== $source.cs, $way"
    dotnet publish single -c Release --use-current-runtime --self-contained -p:$way=true -o $way > publish.log 2>&1 || cat publish.log
    $way/single
    rm $source.pdf
  done
done
