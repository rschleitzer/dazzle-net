<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(define (page content)
  (make simple-page-sequence
    page-width: 300pt page-height: 400pt
    left-margin: 50pt right-margin: 50pt top-margin: 50pt bottom-margin: 50pt
    content))
(define (rgb r g b)
  (color (color-space "ISO/IEC 10179:1996//Color-Space Family::Device RGB")
         r g b))
(define (cell text) (make table-cell (literal text)))

(define thick
  (make table-border line-thickness: 4pt color: (rgb 1 0 0)
                     border-priority: 9))
(define thin
  (make table-border line-thickness: 1pt border-priority: 1))

(root
  (page
    (make table before-row-border: thin
      (make table-row
        (make table-cell cell-before-row-border: thick
                         cell-after-row-border: thick
                         cell-after-column-border: thick
          (literal "a"))
        (make table-cell cell-before-column-border: thin (literal "b")))
      (make table-row cell-before-row-border: thin
        (cell "c") (cell "d")))))
</style-specification-body>
</style-specification>
</style-sheet>
