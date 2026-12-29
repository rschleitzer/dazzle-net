<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(define yellow
  (color (color-space "ISO/IEC 10179:1996//Color-Space Family::Device RGB")
         1 1 0.6))
(define (line text) (make paragraph (literal text)))

(root
  (make simple-page-sequence
    page-width: 300pt page-height: 200pt
    left-margin: 40pt right-margin: 40pt top-margin: 40pt bottom-margin: 40pt
    (make box box-type: 'both background-color: yellow
      start-indent: 10pt space-after: 6pt
      (line "in a box")
      (make paragraph space-before: 4pt (literal "4pt below it")))
    (make paragraph
      (literal "text, ")
      (make box display?: #f (literal "a box in it"))
      (literal ", and text"))
    (make display-group
      (literal "text without a paragraph")
      (line "a paragraph")
      (literal "text again"))))
</style-specification-body>
</style-specification>
</style-sheet>
