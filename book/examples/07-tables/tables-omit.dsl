<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(define (page content)
  (make simple-page-sequence
    page-width: 200pt page-height: 100pt
    left-margin: 20pt right-margin: 20pt top-margin: 20pt bottom-margin: 20pt
    content))

(define (row text) (make table-row (make table-cell (literal text))))

; none of these is taken
(root
  (page
    (make table
          table-part-omit-middle-header?: #t
          table-part-omit-middle-footer?: #f
          border-omit-at-break?: #t
          table-corner-radius: 5pt
          before-row-border: (make table-border border-alignment: 'end)
      (make table-part keep: 'page break-before: 'page
        (make sequence label: 'header (row "header"))
        (make sequence label: 'footer (row "footer"))
        (row "1") (row "2") (row "3") (row "4") (row "5")))))
</style-specification-body>
</style-specification>
</style-sheet>
