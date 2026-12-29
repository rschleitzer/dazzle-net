<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(define-column-set-model two
  (column-subset
    (column (x-origin 0pt) (width 100pt))
    (column (x-origin 120pt) (width 100pt))
    (balance? #t)))

(define (line text) (make paragraph (literal text)))

(root
  (make simple-page-sequence
    page-width: 300pt page-height: 140pt
    left-margin: 40pt right-margin: 40pt top-margin: 40pt bottom-margin: 40pt
    (line "above the set")
    (make column-set-sequence column-set-model: two
      space-before: 6pt space-after: 6pt
      (line "one") (line "two") (line "three") (line "four")
      (line "five") (line "six") (line "seven") (line "eight")
      (line "nine") (line "ten") (line "eleven"))
    (line "below the set")))
</style-specification-body>
</style-specification>
</style-sheet>
