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

(define (inner)
  (make table table-border: (make table-border color: (rgb 1 0 0))
    (make table-part
      (make sequence label: 'header (make table-row (cell "h")))
      (make table-row (cell "x") (cell "y")))))

(root
  (page
    (make display-group
      (make table table-border: #t
        (make table-column width: 50pt)
        (make table-row
          (cell "a")
          (make table-cell (inner))))
      ; in a header row it is no table
      (make table space-before: 12pt
        (make table-part
          (make sequence label: 'header
            (make table-row
              (cell "b")
              (make table-cell
                (make table
                  (make table-row (cell "c") (cell "d"))))))
          (make table-row (cell "e")))))))
</style-specification-body>
</style-specification>
</style-sheet>
