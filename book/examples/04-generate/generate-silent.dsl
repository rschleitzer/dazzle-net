<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(declare-flow-object-class entity
  "UNREGISTERED::James Clark//Flow Object Class::entity")
(declare-flow-object-class element
  "UNREGISTERED::James Clark//Flow Object Class::element")
(declare-flow-object-class empty-element
  "UNREGISTERED::James Clark//Flow Object Class::empty-element")

(declare-flow-object-class nobodys
  "UNREGISTERED::Nobody//Flow Object Class::nobodys")

(root
  (make entity system-id: "generate-silent.txt"
    (make nobodys (literal "1 "))
    (make elemnt gi: "a" (literal "2 "))
    (make element gi: "a" colour: "red" (literal "3"))
    (make element (literal "4"))
    (make empty-element gi: "br" (literal "5"))
    (literal "<?render draft?>6 ")
    (make entity (literal "7"))))
</style-specification-body>
</style-specification>
</style-sheet>
