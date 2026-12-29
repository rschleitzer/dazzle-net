<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">

(define (name nd)
  (string-upcase (data nd)))

(root
  (make simple-page-sequence
    font-family-name: "Arial"
    left-magin:       50pt
    (process-children)))

(element title
  (make paragraf
    (literal (name (current-node)))))

(element para
  (make paragraph
    (literal (car '()))))

(element note
  (make paragraph
    (process-children))
