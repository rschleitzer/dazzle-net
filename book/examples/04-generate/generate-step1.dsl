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

(define (line #!rest strings)
  (make formatting-instruction
    data: (string-append (apply string-append strings) "\U-000D;")))

(define (name-of node)
  (attribute-string "name" node))

(define (children-named name)
  (select-elements (children (current-node)) name))

(element model
  (make directory path: "step1"
    (process-children)))

(element record
  (make entity system-id: (string-append (name-of (current-node)) ".cs")
    (line "public class " (name-of (current-node)))
    (line "{")
    (process-node-list (children-named "field"))
    (line "}")))

(element field
  (line "    public string " (name-of (current-node)) " { get; set; }"))
</style-specification-body>
</style-specification>
</style-sheet>
