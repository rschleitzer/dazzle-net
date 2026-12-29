<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(declare-flow-object-class entity
  "UNREGISTERED::James Clark//Flow Object Class::entity")
(declare-flow-object-class element
  "UNREGISTERED::James Clark//Flow Object Class::element")

(define eol "\U-000D;")

(define (file name content)
  (make entity system-id: name content))

(root
  (sosofo-append
    (file "dev-transform-1.txt"
      (sosofo-append (literal "a" eol) (literal "b")))
    (file "dev-transform-2.txt"
      (literal "a" eol "b"))
    (file "dev-transform-3.txt"
      (literal "a" eol eol "b"))
    (file "dev-transform-4.txt"
      (sosofo-append (make element gi: "e" (literal "a"))
                     (make element gi: "e" (literal eol "b"))))
    (file "dev-transform-5.txt"
      (make element gi: "e" (literal "a" eol)))
    (file "dev-transform-6.txt"
      (literal "a\U-000A;b"))))
</style-specification-body>
</style-specification>
</style-sheet>
