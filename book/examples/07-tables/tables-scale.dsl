<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(define (page content)
  (make simple-page-sequence
    page-width: 300pt page-height: 600pt
    left-margin: 50pt right-margin: 50pt top-margin: 50pt bottom-margin: 50pt
    content))

(define (picture name scaling)
  (make external-graphic display?: #t entity-system-id: name scale: scaling))

(define (within width height scaling)
  (make external-graphic display?: #t entity-system-id: "rgb.png"
    max-width: width max-height: height scale: scaling))

(root
  (page
    (make display-group
      (picture "rgb.png" 'max-uniform)   ; 60 by 30 pixels, no resolution
      (picture "dpi.png" 'max-uniform)   ; the same with 144 dots to the inch
      (picture "rgb.png" 2)
      (picture "rgb.png" 0.5)
      (picture "rgb.png" '(1 2))
      (within 100pt 20pt 'max-uniform)
      (within 100pt 20pt 'max)
      (within 10pt 10pt 1)
      (make external-graphic display?: #t entity-system-id: "rgb.png"
        max-width: 250pt)
      (make external-graphic display?: #t entity-system-id: "rgb.png"
        start-indent: 160pt)
      (make external-graphic display?: #t entity-system-id: "rgb.png"
        display-alignment: 'end space-before: 10pt)
      (make paragraph (literal "after")))))
</style-specification-body>
</style-specification>
</style-sheet>
