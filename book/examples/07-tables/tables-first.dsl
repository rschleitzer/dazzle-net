<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(define (head text)
  (make table-cell font-weight: 'bold (literal text)))

(root
  (make simple-page-sequence
    page-width: 300pt page-height: 200pt
    left-margin: 50pt right-margin: 50pt top-margin: 50pt bottom-margin: 50pt
    (process-children)))

(element stock
  (make table
    table-width: 150pt
    before-row-border: #t after-row-border: #t
    cell-before-row-margin: 2pt cell-after-row-margin: 2pt
    (make table-column width: (table-unit 2))
    (make table-column width: (table-unit 1))
    (make table-part
      (make sequence label: 'header
        (make table-row
          cell-after-row-border: #t
          (head "Item") (head "Number")))
      (process-children))))

(element item (make table-row (process-children)))
(element name (make table-cell (process-children)))
(element number (make table-cell quadding: 'end (process-children)))
</style-specification-body>
</style-specification>
</style-sheet>
