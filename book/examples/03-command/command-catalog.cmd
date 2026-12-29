d=command-cat-b/command-public.sgml
export SGML_CATALOG_FILES=command-cat-a/catalog
dazzle -c command-cat-c/catalog -d command-text.dsl $d
cat command-text.txt
dazzle -d command-text.dsl $d
cat command-text.txt
SP_USE_DOCUMENT_CATALOG=no dazzle -d command-text.dsl $d
cat command-text.txt
