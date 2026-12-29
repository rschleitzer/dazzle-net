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

(element memo
  (let ((subject (data (select-elements (children (current-node))
                                        "subject"))))
    (make entity system-id: "generate-attributes.txt"
      (make element gi: "memo"
        attributes: (list (list "date" (attribute-string "date"))
                          (list "title" subject))
        (literal "Fish & \"chips\" < 5"))
      (make empty-element gi: "sign"
        attributes: '(("text" "Fish & \"chips\" < 5") ("side" "left"))))))
</style-specification-body>
</style-specification>
</style-sheet>
