<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(declare-flow-object-class directory
  "UNREGISTERED::Dazzle//Flow Object Class::directory")
(declare-flow-object-class entity
  "UNREGISTERED::James Clark//Flow Object Class::entity")
(declare-flow-object-class entity-ref
  "UNREGISTERED::James Clark//Flow Object Class::entity-ref")
(declare-flow-object-class element
  "UNREGISTERED::James Clark//Flow Object Class::element")
(declare-flow-object-class empty-element
  "UNREGISTERED::James Clark//Flow Object Class::empty-element")
(declare-flow-object-class document-type
  "UNREGISTERED::James Clark//Flow Object Class::document-type")
(declare-flow-object-class processing-instruction
  "UNREGISTERED::James Clark//Flow Object Class::processing-instruction")
(declare-flow-object-class formatting-instruction
  "UNREGISTERED::James Clark//Flow Object Class::formatting-instruction")

(root
  (make directory path: "ref-extensions-made"
    (make entity system-id: "page.xml"
      (make document-type name: "page" system-id: "page.dtd")
      (make processing-instruction data: "page break")
      (make element gi: "page" attributes: '(("id" "one") ("title" "a & b"))
        (literal "a < b ")
        (make entity-ref name: "who")
        (make empty-element gi: "rule" attributes: '(("width" "3")))
        (make formatting-instruction data: "1 < 2 & 3")))))
</style-specification-body>
</style-specification>
</style-sheet>
