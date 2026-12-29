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
(define (line text) (make paragraph (literal text)))

(element doc (page (process-children)))
(element p
  (make paragraph
    keep-with-next?: (equal? (attribute-string "role") "heading")
    (process-children)))
(element table (make table (process-children)))
(element row (make table-row (process-children)))
(element cell
  (make table-cell cell-before-row-margin: 2pt
    (make paragraph (process-children))))
(element mark (empty-sosofo))
</style-specification-body>
</style-specification>
</style-sheet>
