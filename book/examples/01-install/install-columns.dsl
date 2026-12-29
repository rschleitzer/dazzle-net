<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet><style-specification><style-specification-body>

(define-column-set-model two
  (column-subset
    (column (x-origin 0pt) (width 220pt))
    (column (x-origin 240pt) (width 211pt))
    (balance? #t)))

(root
  (make simple-page-sequence
    (make column-set-sequence
      column-set-model: two
      (process-children))))

(element p
  (make paragraph (process-children)))

</style-specification-body></style-specification></style-sheet>
