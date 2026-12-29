<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(declare-characteristic letter-spacing
  "UNREGISTERED::Dazzle//Characteristic::letter-spacing" 0pt)

(define (page content)
  (make simple-page-sequence
    page-width: 300pt page-height: 400pt
    left-margin: 50pt right-margin: 50pt top-margin: 20pt bottom-margin: 20pt
    content))

(define (spaced length)
  (make paragraph
    (make sequence letter-spacing: length (literal "as it is"))
    (literal "|")))
(root
  (page
    (make display-group
      (spaced 0pt)
      (spaced 2pt)
      (spaced -0.5pt))))
</style-specification-body>
</style-specification>
</style-sheet>
