# An image twice, one that cannot be read, one that is not there, and a PDF.
python3 -I dev-write-image.py
dazzle -t pdf -o dev-write-fonts.pdf -d dev-write-fonts.dsl \
  "$DAZZLE_SGML/xml.dcl" dev-layout.xml
dazzle -t pdf -o dev-write-images.pdf -d dev-write-images.dsl \
  "$DAZZLE_SGML/xml.dcl" dev-layout.xml
grep -a -o "/Subtype/Image" dev-write-images.pdf | wc -l | tr -d ' '
