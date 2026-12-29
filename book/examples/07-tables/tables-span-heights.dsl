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
    (make table cell-before-row-border: #t
      (make table-row
        (make table-cell n-rows-spanned: 2
          (make paragraph (literal "1"))
          (make paragraph (literal "2"))
          (make paragraph (literal "3")))
        (cell "a"))
      (make table-row (cell "b"))
      (make table-row (cell "c") (cell "d")))))
</style-specification-body>
</style-specification>
</style-sheet>
