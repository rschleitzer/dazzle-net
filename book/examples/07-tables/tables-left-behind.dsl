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
      (make rule line-thickness: 5pt)
      (make table before-row-border: #t
        (make table-row (cell "a")))
      (make table before-row-border: #t line-thickness: 1pt
        (make table-row (cell "b")))
      (make table before-row-border: (make table-border line-thickness: 1pt)
        (make table-row (cell "c"))))))
</style-specification-body>
</style-specification>
</style-sheet>
