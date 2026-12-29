<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">

(root
  (make simple-page-sequence
    font-family-name: "Helvetica"
    font-size:        11pt
    (process-children)))

(element invoice
  (sosofo-append
    (if (string-ci=? (attribute-string "kind") "credit")
        (make paragraph (literal "CREDIT NOTE"))
        (empty-sosofo))
    (process-children)))

(element line
  (make paragraph (process-children)))
