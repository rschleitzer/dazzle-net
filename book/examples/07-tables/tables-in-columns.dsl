<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(define-column-set-model two
  (column-subset (column (x-origin 0pt) (width 70pt))
                 (column (x-origin 90pt) (width 70pt))))
(define (page content)
  (make simple-page-sequence
    page-width: 200pt page-height: 100pt
    left-margin: 20pt right-margin: 20pt top-margin: 20pt bottom-margin: 20pt
    content))

(define (row text) (make table-row (make table-cell (literal text))))

(root
  (page
    (make column-set-sequence column-set-model: two
      (make table
        (make table-part
          (make sequence label: 'header (row "header"))
          (row "1") (row "2") (row "3") (row "4") (row "5"))))))
</style-specification-body>
</style-specification>
</style-sheet>
