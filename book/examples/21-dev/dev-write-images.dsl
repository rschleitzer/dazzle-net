<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(define (image file)
  (make external-graphic display?: #t entity-system-id: file max-width: 60pt))

(root
  (make simple-page-sequence font-family-name: "Arial"
    page-width: 200pt page-height: 200pt
    left-margin: 20pt right-margin: 20pt top-margin: 20pt bottom-margin: 20pt
    (make external-graphic display?: #t entity-system-id: "dev-write-image.png")
    (image "dev-write-image.png")
    (image "dev-write-broken.png")
    (image "dev-write-nowhere.png")
    (image "dev-write-fonts.pdf")
    (make paragraph (literal "below"))))
</style-specification-body>
</style-specification>
</style-sheet>
