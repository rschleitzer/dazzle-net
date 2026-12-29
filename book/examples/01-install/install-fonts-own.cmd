# Font files of one's own in the font directory of the home directory, and
# a file named by its path. (HOME is a scratch directory here; the two
# faces of the house are Georgia's, the sans is Verdana, under other names.)
system=/System/Library/Fonts/Supplemental
home="$PWD/home"
mkdir -p "$home/Library/Fonts" "$home/fonts"
cp "$system/Georgia.ttf" "$home/Library/Fonts/House Serif.ttf"
cp "$system/Georgia Bold.ttf" "$home/Library/Fonts/House Serif Bold.ttf"
cp "$system/Verdana.ttf" "$home/fonts/HouseSans-Regular.ttf"
sed "s|fonts/HouseSans|$home/&|" install-fonts-own.xml > install-fonts-path.xml
HOME="$home" dazzle -t pdf -o home/install-fonts-own.pdf -d install-fonts.dsl "$DAZZLE_SGML/xml.dcl" install-fonts-path.xml
echo "[exit $?]"
grep -a -o 'BaseFont/[A-Z]*+[A-Za-z,#0-9]*' home/install-fonts-own.pdf | sed 's/.*+//' | sort -u
rm home/install-fonts-own.pdf
