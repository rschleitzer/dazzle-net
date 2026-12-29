# A program of one file. The SDK keeps the build of such a program in a
# directory of its own in the user's home, whatever HOME says; those with the
# name of this one are taken away again.
# needs: network
. ./install-feed.sh
feed one-file && cd one-file
cp ../install-letter.* .
cp ../install-file.txt install-file-letter.cs
dotnet run install-file-letter.cs
kept="$(dirname "$(cd ~ && pwd)")/$(id -un)"
rm -rf "$kept/Library/Application Support/dotnet/runfile/install-file-letter-"* \
  "$kept/.local/share/dotnet/runfile/install-file-letter-"*
