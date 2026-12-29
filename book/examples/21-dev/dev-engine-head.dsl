<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet><style-specification><style-specification-body>

(define (cells)
  (sosofo-append
    (make table-cell
      (make table
        (make table-row
          (make table-cell (literal "inner")))))
    (make table-cell (literal "second"))))

(define (tide)
  (make paragraph
    (make link
      destination: (sgml-document-address "https://example.org/" "")
      (literal "Tide"))))

(root (make simple-page-sequence
        (make table
          (make table-part
            content-map: '((head header))
            (make table-row label: 'head (make table-cell (tide)))
            (make table-row label: 'head (cells))
            (make table-row (make table-cell (tide)))
            (make table-row (cells))))))

</style-specification-body></style-specification></style-sheet>
