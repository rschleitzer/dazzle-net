<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet><style-specification><style-specification-body>

(define-page-model sheet
  (width 300pt) (height 200pt)
  (region (x-origin 20pt) (y-origin 20pt)
          (width 260pt) (height 160pt)))

(root
  (make page-sequence
    initial-page-models: (list sheet)
    repeat-page-models: (list sheet)
    (process-children)))

(element p
  (make paragraph (process-children)))

</style-specification-body></style-specification></style-sheet>
