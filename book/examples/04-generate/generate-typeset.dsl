<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(declare-flow-object-class entity
  "UNREGISTERED::James Clark//Flow Object Class::entity")

(root
  (make entity system-id: "generate-typeset.txt"
    (make simple-page-sequence
      center-header: (literal "HEADER ")
      (make paragraph font-weight: 'bold (literal "one"))
      (make paragraph (literal "two"))
      (make table
        (make table-row
          (make table-cell (literal "cell")))))))
</style-specification-body>
</style-specification>
</style-sheet>
