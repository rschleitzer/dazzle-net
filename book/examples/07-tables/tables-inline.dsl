<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(define (page content)
  (make simple-page-sequence
    page-width: 300pt page-height: 400pt
    left-margin: 50pt right-margin: 50pt top-margin: 50pt bottom-margin: 50pt
    content))

(declare-characteristic grows-line?
  "UNREGISTERED::Dazzle//Characteristic::grows-line?" #t)

(define (line shift grows)
  (make paragraph space-after: 20pt
    (literal "x")
    (make external-graphic entity-system-id: "rgb.png"
      position-point-shift: shift grows-line?: grows)
    (literal "y")))

(root
  (page
    (make display-group
      (line 0pt #t)
      (line -10pt #t)
      (line 10pt #t)
      (line -10pt #f)
      (make paragraph (literal "after")))))
</style-specification-body>
</style-specification>
</style-sheet>
