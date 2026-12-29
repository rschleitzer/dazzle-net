<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(define (page content)
  (make simple-page-sequence
    font-family-name: "Arial"
    page-width: 200pt page-height: 100pt
    left-margin: 20pt right-margin: 20pt top-margin: 20pt bottom-margin: 20pt
    content))
(define (line text) (make paragraph background-color: #f (literal text)))
(define rgb (color-space "ISO/IEC 10179:1996//Color-Space Family::Device RGB"))

(define (cell blue border content)
  (make table-cell
    cell-background?: #t background-color: (color rgb 0.75 0.75 blue)
    cell-before-row-border: border
    content))
(define thin (make table-border line-thickness: 1pt))

(root
  (page
    (make table
      (make table-row (cell 1 thin (line "outer one")))
      (make table-row
        (cell 1 thin
          (make table (make table-row (cell 0.5 #f (line "inner")))))))))
</style-specification-body>
</style-specification>
</style-sheet>
