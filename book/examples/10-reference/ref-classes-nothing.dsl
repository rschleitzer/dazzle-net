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
      (line "alignment-point" (make alignment-point))
      (line "character" (make character char: #\b))
      (line "rule, vertical" (make rule orientation: 'vertical length: 9pt))
      (line "rule, escapement"
        (make rule orientation: 'escapement length: 9pt))
      (line "table-border" (make table-border)))))
</style-specification-body>
</style-specification>
</style-sheet>
