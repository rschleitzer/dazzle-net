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
      (make table
        (make table-column width: (* 2 (table-unit 1)))
        (make table-column width: 50pt)
        (make table-row (cell "a") (cell "b")))
      (make rule length: (* 0.5 (display-size)))
      (make rule length: (* 0.5 80pt)))))
</style-specification-body>
</style-specification>
</style-sheet>
