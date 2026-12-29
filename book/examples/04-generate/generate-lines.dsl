<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(declare-flow-object-class entity
  "UNREGISTERED::James Clark//Flow Object Class::entity")
(declare-flow-object-class formatting-instruction
  "UNREGISTERED::James Clark//Flow Object Class::formatting-instruction")

(define eol "\U-000D;")

(define (instruction string)
  (make formatting-instruction data: string))

(root
  (sosofo-append
    (make entity system-id: "generate-lines-1.txt"
      (literal "one" eol)
      (literal "two" eol))
    (make entity system-id: "generate-lines-2.txt"
      (literal "one" eol "two" eol "three"))
    (make entity system-id: "generate-lines-3.txt"
      (instruction (string-append "one" eol "two" eol "three" eol)))
    (make entity system-id: "generate-lines-4.txt"
      (instruction (string-append "one\U-000A;two&#13;three
four&#RE;five" eol)))))
</style-specification-body>
</style-specification>
</style-sheet>
