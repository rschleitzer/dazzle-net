<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(define (say weight) (make sequence font-weight: weight (literal "x ")))
(root
  (make simple-page-sequence
    (make paragraph
      (say 'light) (say 'medium) (say 'semi-bold)
      (say 'bold) (say 'extra-bold) (say 'ultra-bold))
    (make paragraph
      font-family-name: "Times New Roman" font-size: 12pt
      (literal "upright ")
      (make sequence font-posture: 'italic (literal "italic "))
      (make sequence font-posture: 'oblique (literal "oblique "))
      (make sequence font-posture: 'back-slanted-italic
        (literal "back-slanted ")))
    (make paragraph
      font-family-name: "No Such Family"
      (literal "another family"))))
</style-specification-body>
</style-specification>
</style-sheet>
