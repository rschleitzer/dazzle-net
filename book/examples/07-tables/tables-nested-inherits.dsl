<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(define (page content)
  (make simple-page-sequence
    page-width: 300pt page-height: 400pt
    left-margin: 50pt right-margin: 50pt top-margin: 50pt bottom-margin: 50pt
    content))
(declare-characteristic min-row-height
  "UNREGISTERED::Dazzle//Characteristic::min-row-height" 0pt)
(define (cell text) (make table-cell (literal text)))

(define (ruled text)
  (make table-cell cell-before-row-border: #t (literal text)))

; a table with a cell "a" and a cell that holds text and a table
(define (outer height inner)
  (make table space-before: 12pt
    (make table-row min-row-height: height
      (cell "a")
      (make table-cell (make paragraph (literal "b")) inner))))

(root
  (page
    (make display-group
      ; the height of the row is inherited by the rows of the inner table
      (outer 40pt
        (make table (make table-row (cell "x")) (make table-row (cell "y"))))
      (outer 40pt
        (make table min-row-height: 0pt
          (make table-row (cell "x")) (make table-row (cell "y"))))
      ; borders given on the inner table are drawn on the outer cell too
      (outer 0pt
        (make table cell-before-row-border: #t
          (make table-row (cell "x") (cell "y"))))
      ; given on the cells they are not
      (outer 0pt
        (make table (make table-row (ruled "x") (ruled "y")))))))
</style-specification-body>
</style-specification>
</style-sheet>
