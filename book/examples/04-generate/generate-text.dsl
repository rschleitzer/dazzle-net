<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(declare-flow-object-class entity
  "UNREGISTERED::James Clark//Flow Object Class::entity")
(declare-flow-object-class element
  "UNREGISTERED::James Clark//Flow Object Class::element")
(declare-flow-object-class formatting-instruction
  "UNREGISTERED::James Clark//Flow Object Class::formatting-instruction")

(element memo
  (sosofo-append
    (make entity system-id: "generate-text-1.txt"
      (process-children))
    (make entity system-id: "generate-text-2.txt"
      (make formatting-instruction data: (data (current-node))))))

(element b
  (make element gi: "em" (process-children)))
</style-specification-body>
</style-specification>
</style-sheet>
