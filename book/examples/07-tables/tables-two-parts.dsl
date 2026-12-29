<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(define (page content)
  (make simple-page-sequence
    page-width: 300pt page-height: 400pt
    left-margin: 50pt right-margin: 50pt top-margin: 50pt bottom-margin: 50pt
    content))
(define (cell text) (make table-cell (literal text)))

(define (row text) (make table-row (cell text)))

(define (part name)
  (make table-part
    (make sequence label: 'header (row (string-append name ", header")))
    (make sequence label: 'footer (row (string-append name ", footer")))
    (row (string-append name ", body"))))

(root (page (make table (part "first") (part "second"))))
</style-specification-body>
</style-specification>
</style-sheet>
