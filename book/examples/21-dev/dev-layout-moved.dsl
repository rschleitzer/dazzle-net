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

(define (heading text)
  (make paragraph keep-with-next?: #t space-after: 6pt (literal text)))
(define (kept text) (make paragraph keep-with-next?: #t (literal text)))

(root
  (page
    (make sequence
      (heading "In place") (line "its text")
      (line "three")
      (heading "Moved") (line "its text")
      (make paragraph break-before: 'page (literal "one")) (line "two")
      (kept "kept") (kept "kept") (kept "kept")
      (line "the next"))))
</style-specification-body>
</style-specification>
</style-sheet>
