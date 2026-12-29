<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(declare-flow-object-class entity
  "UNREGISTERED::James Clark//Flow Object Class::entity")
(declare-flow-object-class directory
  "UNREGISTERED::Dazzle//Flow Object Class::directory")

(root
  (make entity system-id: "generate-lost.txt"
    (literal "[")
    (make directory path: "generate-memo.xml"
      (make entity system-id: "one.txt"
        (literal "where does this go?")))
    (literal "]")))
</style-specification-body>
</style-specification>
</style-sheet>
