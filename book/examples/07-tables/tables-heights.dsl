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

(declare-characteristic min-row-height
  "UNREGISTERED::Dazzle//Characteristic::min-row-height" 0pt)
(declare-characteristic row-height
  "UNREGISTERED::Dazzle//Characteristic::row-height" 0pt)

(define (lines #!rest texts)
  (apply sosofo-append
    (map (lambda (text) (make paragraph (literal text))) texts)))

(root
  (page
    (make table cell-before-row-border: #t
      (make table-row min-row-height: 20pt (cell "at least 20pt"))
      (make table-row min-row-height: 20pt
        (make table-cell (lines "1" "2" "3")))
      (make table-row row-height: 20pt
        (make table-cell (lines "4" "5" "6")))
      (make table-row
        (make table-cell row-height: 40pt (literal "a cell asks")))
      (make table-row (cell "last")))))
</style-specification-body>
</style-specification>
</style-sheet>
