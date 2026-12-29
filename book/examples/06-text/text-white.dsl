<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(define (page content)
  (make simple-page-sequence
    page-width: 300pt page-height: 400pt
    left-margin: 50pt right-margin: 50pt top-margin: 20pt bottom-margin: 20pt
    content))

(define text "one   two
 three	four")
(root
  (page
    (make display-group space-after: 6pt
      (make paragraph (literal text))
      (make paragraph space-before: 6pt lines: 'asis (literal text))
      (make paragraph space-before: 6pt input-whitespace-treatment: 'preserve
        (literal text))
      (make paragraph space-before: 6pt lines: 'asis-wrap
        (literal "  a line of verbatim text that is wider than the page"))
      (make paragraph space-before: 6pt lines: 'asis
        (literal "  a line of verbatim text that is wider than the page"))
      (make paragraph space-before: 6pt lines: 'none
        (literal text " and more words than there is room for")))))
</style-specification-body>
</style-specification>
</style-sheet>
