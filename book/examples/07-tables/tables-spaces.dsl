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

(root
  (page
    (make display-group
      (make paragraph (literal "before"))
      (make table space-before: 10pt space-after: 5pt keep: 'page
        (make table-row (cell "a"))
        (make table-part break-before: 'page space-before: 10pt
          (make table-row (cell "b"))))
      (make paragraph keep-with-next?: #t (literal "a caption"))
      (make table
        (make table-row (cell "c"))
        (make table-row (cell "d"))))))
</style-specification-body>
</style-specification>
</style-sheet>
