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

(define yellow (rgb 1 1 0))

(define (row #!rest cells)
  (make table-row min-row-height: 20pt (apply sosofo-append cells)))

(declare-characteristic min-row-height
  "UNREGISTERED::Dazzle//Characteristic::min-row-height" 0pt)

(root
  (page
    (make table
      (row (make table-cell background-color: yellow cell-background?: #t
             (literal "a"))
           (make table-cell background-color: yellow
             (literal "b"))
           (make table-cell background-color: yellow cell-background?: #t
             (empty-sosofo))
           (make table-cell background-color: yellow (empty-sosofo)))
      (row (make table-cell background-color: yellow cell-background?: #t
                            cell-before-row-border: #t
             (literal "c"))))))
</style-specification-body>
</style-specification>
</style-sheet>
