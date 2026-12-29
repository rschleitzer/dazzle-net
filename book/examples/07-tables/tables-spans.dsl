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

(root
  (page
    (make display-group
      (make table table-border: #t
            cell-after-column-border: #t cell-after-row-border: #t
        (make table-row
          (make table-cell n-rows-spanned: 2 (literal "a"))
          (make table-cell n-columns-spanned: 2 (literal "b")))
        (make table-row
          (make table-cell column-number: 2 (literal "c"))
          (cell "d")))
      ; without a column number the cell lies on the one that spans
      (make table space-before: 12pt
        (make table-row
          (make table-cell n-rows-spanned: 2 (literal "e"))
          (cell "f"))
        (make table-row
          (cell "g"))))))
</style-specification-body>
</style-specification>
</style-sheet>
