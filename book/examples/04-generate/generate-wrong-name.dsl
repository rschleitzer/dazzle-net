<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(declare-flow-object-class entity
  "UNREGISTERED::James Clark//Flow Object Class::entity")

(element memo
  (make entity system-id: "generate-wrong-name.txt"
    (process-children)))

(element subject
  (literal "[" (upcase (data (current-node))) "]"))

(element p
  (literal "(" (car '()) ")"))
</style-specification-body>
</style-specification>
</style-sheet>
