<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet><style-specification><style-specification-body>

(define note-border
  (make table-border color: (color (color-space "ISO/IEC 10179:1996//Color-Space Family::Device RGB") 1 0 0)))

(root (make simple-page-sequence
        font-size: 12pt
        center-footer: (page-number-sosofo)
        (process-children)))

(element p (make paragraph
             space-before: 6pt
             start-indent: 10pt
             (process-children)))

(element doc
  (sosofo-append
    (process-children)
    (make table
      (make table-row
        (make table-cell
          cell-before-row-border: note-border
          (literal "Tide"))))))

</style-specification-body></style-specification></style-sheet>
