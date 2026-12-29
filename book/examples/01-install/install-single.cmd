# The first program as one file and as native code.
# needs: network
. ./install-feed.sh
feed one && cd one
cp ../install-letter.* .
dotnet new console -n single > new.log || cat new.log
dotnet add single package Dazzle.Pdf --version $version > add.log || cat add.log
cp ../install-program.cs single/Program.cs
for way in PublishSingleFile PublishAot; do
  echo "== $way"
  dotnet publish single -c Release --use-current-runtime --self-contained -p:$way=true -o $way > publish.log 2>&1 || cat publish.log
  $way/single
  rm install-program.pdf
  ls $way | grep -v "pdb\|dSYM\|dbg"
done
