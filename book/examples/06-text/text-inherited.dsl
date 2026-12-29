<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">

(root
  (make simple-page-sequence
    font-family-name: "Arial"
    font-size:        10pt
    start-indent:     5pt
    (process-children)))

(element block
  (make display-group
    start-indent: (+ (inherited-start-indent) 14pt)
    (process-children)))

(element p
  (make paragraph (process-children)))
