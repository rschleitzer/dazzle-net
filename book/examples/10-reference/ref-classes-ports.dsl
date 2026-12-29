<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
; the element of the document says which class is made
(define (port name)
  (make sequence label: name (literal "content of a port")))

(root
  (make simple-page-sequence
    (make paragraph (process-children))))

(element fraction (make fraction (port 'numerator)))
(element script (make script (port 'pre-sup)))
(element mark (make mark (port 'over-mark)))
(element fence (make fence (port 'open)))
(element radical (make radical (port 'degree)))
(element math-operator (make math-operator (port 'operator)))
(element table
  (make table
    (make table-part
      (make sequence label: 'header
        (make table-row (make table-cell (literal "header")))))))
(element multi-mode
  (make multi-mode multi-modes: '(#f extra) (port 'extra)))
</style-specification-body>
</style-specification>
</style-sheet>
