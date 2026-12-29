<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(define (page height content)
  (make simple-page-sequence font-family-name: "Arial"
    page-width: 200pt page-height: height
    left-margin: 20pt right-margin: 20pt top-margin: 0pt bottom-margin: 0pt
    content))
(define (line text) (make paragraph (literal text)))

(root
  (make sequence
    (page 12.6pt
      (make sequence font-size: 3pt line-spacing: 4.2pt
        (line "one") (line "two") (line "three")))
    (page 60pt
      (make sequence line-spacing: 24pt min-post-line-spacing: 16pt
        (line "one") (line "two") (line "three")))
    (page 60pt
      (make sequence
        (make paragraph line-spacing: 90pt (literal "too high for a page"))
        (line "one")))))
</style-specification-body>
</style-specification>
</style-sheet>
