<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(define (page content)
  (make simple-page-sequence
    font-family-name: "Arial"
    page-width: 200pt page-height: 100pt
    left-margin: 20pt right-margin: 20pt top-margin: 20pt bottom-margin: 20pt
    content))
(define (line text) (make paragraph (literal text)))

(define-column-set-model two
  (column-subset
    (column (x-origin 0pt) (width 70pt)) (column (x-origin 90pt) (width 70pt))))

(root
  (page
    (make sequence
      (line "one") (line "two") (line "three")
      (make column-set-sequence column-set-model: two
        (make paragraph line-spacing: 30pt (literal "high"))
        (line "next")
        (make paragraph keep-with-next?: #t (literal "kept"))
        (line "with it"))
      (line "below"))))
</style-specification-body>
</style-specification>
</style-sheet>
