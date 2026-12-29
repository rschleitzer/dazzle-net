<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet><style-specification><style-specification-body>

(define-column-set-model two
  (column-subset (column (x-origin 0pt) (width 200pt))
                 (column (x-origin 220pt) (width 200pt))))

(root (make simple-page-sequence
        (make column-set-sequence
          column-set-model: two
          (make paragraph
            span: 2
            (process-children)))))

</style-specification-body></style-specification></style-sheet>
