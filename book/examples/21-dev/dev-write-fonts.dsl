<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(define (line family weight posture text)
  (make paragraph
    font-family-name: family font-weight: weight font-posture: posture
    (literal text)))

(root
  (make simple-page-sequence
    page-width: 300pt page-height: 200pt
    left-margin: 20pt right-margin: 20pt top-margin: 20pt bottom-margin: 20pt
    (line "Arial" 'medium 'upright "Arial")
    (line "Helvetica" 'medium 'upright "Helvetica")
    (line "Nowhere Sans" 'bold 'upright "Nowhere Sans, bold")
    (line "Impact" 'bold 'italic "Impact, bold and italic")
    (line "Arial" 'light 'back-slanted-oblique "light and slanted back")))
</style-specification-body>
</style-specification>
</style-sheet>
