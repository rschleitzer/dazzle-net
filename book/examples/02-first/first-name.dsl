<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet><style-specification><style-specification-body>

(declare-flow-object-class entity
  "UNREGISTERED::James Clark//Flow Object Class::entity")

; what ends a line: a string that holds a line end and nothing else
(define line-end "
")

(element memo
  (make entity
    system-id: "first-name.txt"
    (literal "MEMO OF " (attribute-string "date") line-end)
    (process-children)))

(element title
  (make sequence
    (process-children)
    (literal line-end)))

(element para
  (make sequence
    (literal "- ")
    (process-children)
    (literal line-ende)))

(element emph
  (make sequence
    (literal "*")
    (process-children)
    (literal "*")))

</style-specification-body></style-specification></style-sheet>
