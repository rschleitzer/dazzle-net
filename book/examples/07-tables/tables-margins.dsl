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

(define (paragraph text) (make paragraph (literal text)))

(root
  (page
    (make display-group
      (make table
            cell-before-row-margin: 3pt cell-after-row-margin: 4pt
            cell-before-column-margin: 5pt cell-after-column-margin: 6pt
            cell-before-column-border: #t
        (make table-row
          (make table-cell (literal "a"))
          (make table-cell quadding: 'end (literal "b"))))
      ; the indent of the table is inherited by what is in its cells
      (make table space-before: 12pt start-indent: 20pt
        (make table-row
          (make table-cell (literal "c"))
          (make table-cell start-indent: 0pt (literal "d"))))
      ; where a cell lower than its row stands
      (make table space-before: 12pt
        (make table-row
          (make table-cell (paragraph "1") (paragraph "2") (paragraph "3"))
          (make table-cell (literal "e"))
          (make table-cell cell-row-alignment: 'center (literal "f"))
          (make table-cell cell-row-alignment: 'end (literal "g"))))
      ; space at the ends of a cell
      (make table space-before: 12pt cell-before-row-border: #t
        (make table-row
          (make table-cell
            (make paragraph space-before: 5pt space-after: 7pt
              (literal "h"))))
        (make table-row
          (make table-cell
            (make paragraph
              space-before: (display-space 5pt conditional?: #f)
              space-after: (display-space 7pt conditional?: #f)
              (literal "i"))))
        (make table-row (make table-cell (literal "j")))))))
</style-specification-body>
</style-specification>
</style-sheet>
