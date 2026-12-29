<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(declare-flow-object-class entity
  "UNREGISTERED::James Clark//Flow Object Class::entity")
(declare-flow-object-class directory
  "UNREGISTERED::Dazzle//Flow Object Class::directory")
(declare-flow-object-class formatting-instruction
  "UNREGISTERED::James Clark//Flow Object Class::formatting-instruction")

(define (file name text)
  (make entity system-id: name
    (make formatting-instruction data: (string-append text "\U-000D;"))))

(root
  (make directory path: "generate-out"
    (file "readme.txt" "one")
    (file "missing/two.txt" "two")
    (make directory path: "source/model"
      (file "Three.cs" "three")
      (file "../Four.cs" "four"))
    (file "source/Five.cs" "five")
    (make entity system-id: "outer.txt"
      (literal "before ")
      (file "inner.txt" "inside")
      (literal "after"))
    (file "readme.txt" "one again")))
</style-specification-body>
</style-specification>
</style-sheet>
