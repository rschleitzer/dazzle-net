python3 tables-pictures.py
mkdir -p tables-names-pictures && cp rgb.png tables-names-pictures/red.png
dazzle -t pdf -o tables-names.pdf -d tables-names.dsl tables-any.sgml
