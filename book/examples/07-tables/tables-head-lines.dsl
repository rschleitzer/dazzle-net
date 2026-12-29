<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">

(define (row)
  (make table-row
    (make table-cell
      (make paragraph (process-children)))))

(root
  (make simple-page-sequence
    font-family-name: "Arial"
    (make table
      (make table-part
        content-map: '((head header))
        (make sequence label: 'head (row))
        (row)))))

(element em
  (make sequence font-weight: 'bold (process-children)))
