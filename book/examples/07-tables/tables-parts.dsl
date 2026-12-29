<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(define (page content)
  (make simple-page-sequence
    page-width: 200pt page-height: 100pt
    left-margin: 20pt right-margin: 20pt top-margin: 20pt bottom-margin: 20pt
    content))
(define (cell text) (make table-cell (literal text)))

(define (row text) (make table-row (cell text)))

(root
  (page
    (make table table-border: #t
      (make table-part
        (make sequence label: 'header (row "header"))
        (make sequence label: 'footer (row "footer"))
        (row "1") (row "2") (row "3") (row "4") (row "5")
        (row "6")))))
</style-specification-body>
</style-specification>
</style-sheet>
