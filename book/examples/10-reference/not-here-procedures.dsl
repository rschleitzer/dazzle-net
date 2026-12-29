<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(declare-flow-object-class entity
  "UNREGISTERED::James Clark//Flow Object Class::entity")

(define (line name value)
  (literal name " " (number->string value) "\U-000D;"))

(element any
  (make entity
    system-id: "not-here-procedures.txt"
    (line "(max 3 7)" (max 3 7))
    (line "(quotient 17 5)" (quotient 17 5))
    (line "(expt 2 10)" (expt 2 10))
    (line "(no-such-name 42)" (no-such-name 42))))
</style-specification-body>
</style-specification>
</style-sheet>
