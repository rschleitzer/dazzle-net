<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(define rgb
  (color-space "ISO/IEC 10179:1996//Color-Space Family::Device RGB"))
(define gray
  (color-space "ISO/IEC 10179:1996//Color-Space Family::Device Gray"))
(define (page content)
  (make simple-page-sequence
    page-width: 300pt page-height: 400pt
    left-margin: 50pt right-margin: 50pt top-margin: 20pt bottom-margin: 20pt
    content))

(root
  (page
    (make display-group
      (make paragraph color: (color rgb 0.75 0 0)
        (literal "red, ")
        (make sequence color: (color gray 0.5) (literal "gray")))
      (make paragraph background-color: (color gray 0.9)
        start-indent: 10pt end-indent: 30pt first-line-start-indent: 8pt
        (literal "on a ground"))
      (make paragraph
        (literal "a word ")
        (make sequence background-color: (color gray 0.9)
          (literal "without one"))))))
</style-specification-body>
</style-specification>
</style-sheet>
