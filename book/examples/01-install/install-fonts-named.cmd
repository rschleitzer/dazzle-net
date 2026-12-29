# (The file is Brush Script of macOS, under another name.)
mkdir -p my-fonts/script
cp "/System/Library/Fonts/Supplemental/Brush Script.ttf" my-fonts/script/file-1.ttf
DAZZLE_FONTS=my-fonts dazzle -t pdf -o install-fonts-named.pdf \
  -d install-fonts-named.dsl "$DAZZLE_SGML/xml.dcl" install-fonts-named.xml
