<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(define (page content)
  (make simple-page-sequence
    page-width: 300pt page-height: 600pt
    left-margin: 20pt right-margin: 20pt top-margin: 20pt bottom-margin: 20pt
    content))

(define (line name flow-object)
  (make paragraph (literal name ": a ") flow-object (literal " c")))

(root
  (page
    (make display-group
      (line "marginalia" (make marginalia (literal "b")))
      (line "sideline" (make sideline (literal "b")))
      (line "multi-mode" (make multi-mode (literal "b")))
      (line "math-sequence" (make math-sequence (literal "b")))
      (line "unmath" (make unmath (literal "b")))
      (line "superscript" (make superscript (literal "b")))
      (line "subscript" (make subscript (literal "b")))
      (line "fraction" (make fraction (literal "b")))
      (line "script" (make script (literal "b")))
      (line "mark" (make mark (literal "b")))
      (line "fence" (make fence (literal "b")))
      (line "radical" (make radical (literal "b")))
      (line "math-operator" (make math-operator (literal "b")))
      (line "grid"
        (make grid grid-n-columns: 2
          (make grid-cell (literal "b1 ")) (make grid-cell (literal "b2"))))
      (line "link"
        (make link destination: (current-node-address) (literal "b")))
      (line "score without a type" (make score (literal "b")))
      ; of a class the engine does not know
      (line "embedded-text" (make embedded-text (literal "b")))
      (line "included-container-area" (make included-container-area (literal "b")))
      (line "side-by-side" (make side-by-side (literal "b")))
      (line "side-by-side-item" (make side-by-side-item (literal "b")))
      (line "aligned-column" (make aligned-column (literal "b")))
      (line "glyph-annotation" (make glyph-annotation (literal "b")))
      (line "multi-line-inline-note" (make multi-line-inline-note (literal "b")))
      (line "emphasizing-mark" (make emphasizing-mark (literal "b")))
      (line "anchor" (make anchor (literal "b"))))))
</style-specification-body>
</style-specification>
</style-sheet>
