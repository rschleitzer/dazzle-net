<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(define-page-model decorated
  (width 300pt) (height 200pt)
  (region (x-origin 40pt) (y-origin 40pt) (width 220pt) (height 120pt)
    (decorate #t)))

(define-page-model unused
  (width 300pt)
  (region (x-origin 40pt) (y-origin 40pt) (width 220pt) (height 120pt)))

(define-column-set-model justified
  (column-subset
    (column (x-origin 0pt) (width 100pt))
    (justify? #t)))

(define-column-set-model filled
  (column-subset (column (x-origin 0pt) (width 100pt)))
  (fill-out #t))

(define-column-set-model placeless
  (column-subset (column (width 100pt))))

(define (columns model)
  (make column-set-sequence column-set-model: model (literal "text")))

(root
  (make simple-page-sequence
    page-width: 300pt page-height: 200pt
    (columns justified)
    (columns filled)
    (columns placeless)
    (make column-set-sequence keep: 'page (literal "text"))))
</style-specification-body>
</style-specification>
</style-sheet>
