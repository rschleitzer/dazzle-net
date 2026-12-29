<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(declare-flow-object-class entity
  "UNREGISTERED::James Clark//Flow Object Class::entity")
(declare-flow-object-class comment
  "UNREGISTERED::Example//Flow Object Class::comment")
(declare-flow-object-class element
  "UNREGISTERED::James Clark//Flow Object Class::element")

(element memo
  (make entity system-id: "dev-transform-comment.txt"
    (make comment data: "generated")
    (make element gi: "memo"
      attributes: (list (list "date" (attribute-string "date"))
                        (list "of" "R&#38;D"))
      (make element gi: "mark" attributes: '(("kind" "end"))
        (literal "text")))))
</style-specification-body>
</style-specification>
</style-sheet>
