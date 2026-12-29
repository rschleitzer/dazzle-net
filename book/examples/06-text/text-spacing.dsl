<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(define (page content)
  (make simple-page-sequence
    page-width: 300pt page-height: 400pt
    left-margin: 50pt right-margin: 50pt top-margin: 20pt bottom-margin: 20pt
    content))

(define (lines)
  (sosofo-append
    (literal "a line in 10pt, and then")
    (make paragraph-break)
    (make sequence font-size: 20pt (literal "a word"))
    (literal " in 20pt")
    (make paragraph-break)
    (literal "a last line in 10pt")))
(root
  (page
    (make display-group line-spacing: 14pt
      (make paragraph (lines))
      (make paragraph space-before: 20pt min-leading: 0pt (lines))
      (make paragraph space-before: 20pt min-post-line-spacing: 6pt (lines))
      (make paragraph space-before: 20pt min-pre-line-spacing: 9pt (lines)))))
</style-specification-body>
</style-specification>
</style-sheet>
