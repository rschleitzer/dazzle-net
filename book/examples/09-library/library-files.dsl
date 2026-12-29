<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(declare-flow-object-class entity
  "UNREGISTERED::James Clark//Flow Object Class::entity")
(declare-flow-object-class directory
  "UNREGISTERED::Dazzle//Flow Object Class::directory")

(element letter
  (make directory
    path: "library-out"
    (make entity
      system-id: "letter.txt"
      (process-children))))

(element para
  (sosofo-append (process-children) (literal "\U-000D;")))
</style-specification-body>
</style-specification>
</style-sheet>
