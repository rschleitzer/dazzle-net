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

(define (cell-in column text)
  (make table-cell column-number: column (literal text)))

(root
  (page
    (make display-group
      (make table
        (make table-row cell-before-row-border: #t (cell "a"))
        (make table-row cell-before-row-border: #t
          (cell "b") (cell "c") (cell "d"))
        (make table-row cell-before-row-border: #t
          (cell-in 2 "e"))
        (make table-row
          (cell-in 3 "f") (cell-in 1 "g")))
      ; cells without a row
      (make table space-before: 12pt
        (make table-cell (literal "h"))
        (make table-cell ends-row?: #t (literal "i"))
        (make table-cell (literal "j"))
        (make table-cell starts-row?: #t (literal "k"))))))
</style-specification-body>
</style-specification>
</style-sheet>
