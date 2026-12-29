<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(define (pages format content)
  (make simple-page-sequence
    font-family-name: "Arial" page-number-format: format
    page-width: 200pt page-height: 100pt
    left-margin: 20pt right-margin: 20pt top-margin: 20pt bottom-margin: 20pt
    center-footer: (page-number-sosofo)
    content))
(define (page-of id)
  (make paragraph
    (literal id " is on page ")
    (with-mode number (process-node-list (element-with-id id)))))
(define (line text) (make paragraph (literal text)))
(mode number (default (current-node-page-number-sosofo)))

(element doc
  (make sequence
    (pages "i" (sosofo-append (page-of "heading") (page-of "end")))
    (pages "1" (sosofo-append
      (process-children)
      (page-of "heading")
      (line "one") (line "two") (line "three")
      (make paragraph (literal "This is page ") (page-number-sosofo))
      (process-node-list (element-with-id "heading"))))))
(element p (make paragraph (process-children)))
(element table (empty-sosofo))
(element mark (empty-sosofo))
</style-specification-body>
</style-specification>
</style-sheet>
