<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(define (page content)
  (make simple-page-sequence
    page-width: 300pt page-height: 400pt
    left-margin: 50pt right-margin: 50pt top-margin: 20pt bottom-margin: 20pt
    content))

(define (shifted by)
  (make paragraph
    (literal "x")
    (make sequence position-point-shift: by font-size: 7pt (literal "2"))
    (literal " y")))
(root
  (page
    (make display-group
      (shifted 0pt) (shifted 4pt) (shifted -3pt))))
</style-specification-body>
</style-specification>
</style-sheet>
