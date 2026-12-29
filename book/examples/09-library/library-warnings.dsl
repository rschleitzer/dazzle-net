<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">

(root
  (make simple-page-sequence
    font-family-name: "Arial"
    (make external-graphic
      entity-system-id: "library-no-logo.png"
      display?:         #t)
    (process-children)))

(element p
  (make paragraph
    space-befor: 6pt
    (process-children)))
