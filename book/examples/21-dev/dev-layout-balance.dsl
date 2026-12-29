<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(define-column-set-model two
  (column-subset
    (column (x-origin 0pt) (width 70pt)) (column (x-origin 90pt) (width 70pt))
    (balance? #t)))
(define (high height text)
  (make paragraph line-spacing: height (literal text)))

(root
  (make simple-page-sequence font-family-name: "Arial"
    page-width: 200pt page-height: 108pt
    left-margin: 20pt right-margin: 20pt top-margin: 20pt bottom-margin: 20pt
    (make column-set-sequence column-set-model: two
      (high 26pt "26") (high 40pt "40") (high 20pt "20"))
    (make column-set-sequence column-set-model: two break-before: 'page
      (high 26pt "26") (high 40pt "40") (high 30pt "30"))))
</style-specification-body>
</style-specification>
</style-sheet>
