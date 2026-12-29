<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(declare-flow-object-class formatting-instruction
  "UNREGISTERED::James Clark//Flow Object Class::formatting-instruction")

(define (lines from to)
  (if (> from to)
      (empty-sosofo)
      (sosofo-append
        (make formatting-instruction
          data: (string-append "line " (number->string from) "\U-000D;"))
        (lines (+ from 1) to))))

(root (lines 1 2000))
</style-specification-body>
</style-specification>
</style-sheet>
