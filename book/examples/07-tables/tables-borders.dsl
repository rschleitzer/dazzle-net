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

(define red (rgb 1 0 0))

(define (one-row #!rest cells)
  (make table-row (apply sosofo-append cells)))

(root
  (page
    (make display-group
      ; 1: all, but the one before the first row
      (make table table-border: #t before-row-border: #f
        (one-row (cell "a")))
      ; 2: a border of its own
      (make table space-before: 12pt
            before-row-border: (make table-border line-thickness: 3pt)
            after-row-border: (make table-border color: red
                                line-dash: (list 0pt 4pt 2pt))
        (one-row (cell "b")))
      ; 3: a border that says nothing is none; one of 0pt draws nothing
      (make table space-before: 12pt
            before-row-border: (make table-border)
            after-row-border: (make table-border line-thickness: 0pt)
        (one-row (cell "c")))
      ; 4: a cell's borders take its colour
      (make table space-before: 12pt
        (make table-row cell-before-row-border: #t
          (cell "d")
          (make table-cell color: red (literal "e"))))
      ; 5: the thickness and the colour of the table
      (make table space-before: 12pt
            table-border: #t line-thickness: 2pt color: red
        (one-row (cell "f"))))))
</style-specification-body>
</style-specification>
</style-sheet>
