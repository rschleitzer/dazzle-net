<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(declare-flow-object-class entity
  "UNREGISTERED::James Clark//Flow Object Class::entity")
(declare-flow-object-class directory
  "UNREGISTERED::Dazzle//Flow Object Class::directory")
(declare-flow-object-class document-type
  "UNREGISTERED::James Clark//Flow Object Class::document-type")
(declare-flow-object-class processing-instruction
  "UNREGISTERED::James Clark//Flow Object Class::processing-instruction")
(declare-flow-object-class element
  "UNREGISTERED::James Clark//Flow Object Class::element")
(declare-flow-object-class empty-element
  "UNREGISTERED::James Clark//Flow Object Class::empty-element")
(declare-flow-object-class entity-ref
  "UNREGISTERED::James Clark//Flow Object Class::entity-ref")
(declare-flow-object-class formatting-instruction
  "UNREGISTERED::James Clark//Flow Object Class::formatting-instruction")

(element memo
  (make directory path: "notes"
    (make entity system-id: "note.txt"
      (make processing-instruction data: "render draft")
      (make document-type name: "note" system-id: "note.dtd")
      (make element gi: "note"
        (process-node-list
          (select-elements (children (current-node)) "subject"))
        (make empty-element gi: "mark")
        (make entity-ref name: "signature"))
      (make formatting-instruction
        data: (string-append "<" "!-- <&> as it is -->")))))

(element subject
  (make element gi: "title" (process-children)))
</style-specification-body>
</style-specification>
</style-sheet>
