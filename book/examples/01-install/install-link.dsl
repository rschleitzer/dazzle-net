<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet><style-specification><style-specification-body>

(root
  (make simple-page-sequence
    (process-children)))

(element p
  (make paragraph
    (make link
      destination: (sgml-document-address "https://example.org/" "")
      (process-children))))

</style-specification-body></style-specification></style-sheet>
