<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(define (page content)
  (make simple-page-sequence
    page-width: 300pt page-height: 400pt
    left-margin: 50pt right-margin: 50pt top-margin: 50pt bottom-margin: 50pt
    content))
(define (cell text) (make table-cell (literal text)))

(define (row #!rest cells)
  (make table-row cell-before-column-border: #t (apply sosofo-append cells)))

(root
  (page
    (make display-group
      ; 1: a length, nothing, table units: 170pt are left for three units
      (make table
        (make table-column width: 30pt)
        (make table-column)
        (make table-column width: (table-unit 2))
        (row (cell "a") (cell "b") (cell "c")))
      ; 2: no columns
      (make table
        (row (cell "a") (cell "b")))
      ; 3: lengths alone are not stretched to the table's width
      (make table table-width: 180pt
        (make table-column width: 30pt)
        (make table-column width: 50pt)
        (row (cell "a") (cell "b")))
      ; 4: more than the table's width
      (make table table-width: 100pt
        (make table-column width: 30pt)
        (make table-column width: 90pt)
        (make table-column)
        (row (cell "a") (cell "b") (cell "c")))
      ; 5: a column by its number; the one after it is the next
      (make table
        (make table-column column-number: 2 width: 40pt)
        (make table-column width: 20pt)
        (row (cell "a") (cell "b") (cell "c")))
      ; 6: a width for two columns together is not taken
      (make table
        (make table-column n-columns-spanned: 2 width: 40pt)
        (row (cell "a") (cell "b") (cell "c")))
      ; 7: table-width: #f, the least width, is the full width too
      (make table table-width: #f
        (row (cell "a") (cell "b")))
      ; 8: between the indents
      (make table start-indent: 20pt end-indent: 10pt
        (row (cell "a") (cell "b")))
      ; 9: narrower, at the end of the room
      (make table display-alignment: 'end table-width: 100pt
        (row (cell "a") (cell "b"))))))
</style-specification-body>
</style-specification>
</style-sheet>
