<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(define (line text) (make paragraph (literal text)))

(define-column-set-model two
  (column-subset
    (column (x-origin 0pt) (width 70pt)) (column (x-origin 90pt) (width 70pt))))

(root
  (make simple-page-sequence
    font-family-name: "Arial"
    page-width: 200pt page-height: 140pt
    left-margin: 20pt right-margin: 20pt top-margin: 20pt bottom-margin: 20pt
    (line "one") (line "two") (line "three") (line "four")
    (make column-set-sequence column-set-model: two
      (line "five") (line "six")
      (make paragraph keep-with-next?: #t space-after: 14pt (literal "Heading"))
      (make paragraph line-spacing: 30pt (literal "its text"))
      (line "and more"))))
</style-specification-body>
</style-specification>
</style-sheet>
