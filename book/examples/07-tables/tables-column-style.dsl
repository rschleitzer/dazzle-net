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

(define (row) (make table-row (cell "a") (cell "b") (cell "c")))

(define (columns)
  (sosofo-append
    (make table-column quadding: 'start)
    (make table-column quadding: 'center)
    (make table-column quadding: 'end)))

(root
  (page
    (make display-group
      ; every column says it
      (make table (columns) (row))
      (make table (make table-part (columns) (row)))
      ; one column says it: it holds for those that say nothing
      (make table
        (make table-column)
        (make table-column quadding: 'end)
        (make table-column)
        (row))
      ; columns before a part
      (make table (columns) (make table-part (row))))))
</style-specification-body>
</style-specification>
</style-sheet>
