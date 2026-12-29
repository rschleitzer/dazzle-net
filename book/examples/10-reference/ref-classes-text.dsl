<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(declare-flow-object-class entity
  "UNREGISTERED::James Clark//Flow Object Class::entity")

(define (line name #!rest flow-objects)
  (sosofo-append (literal name ": ") (apply sosofo-append flow-objects)
                 (literal "\U-000D;")))

(define (row name) (make table-row (make table-cell (literal name))))

(root
  (make entity system-id: "ref-classes-text.txt"
    (line "paragraph"
      (make paragraph (literal "a")) (make paragraph (literal "b")))
    (line "paragraph-break"
      (literal "a") (make paragraph-break) (literal "b"))
    (line "display-group, box, scroll"
      (make display-group (literal "a")) (make box (literal "b"))
      (make scroll (literal "c")))
    (line "line-field, leader, score, link"
      (make line-field (literal "a")) (make leader (literal "b"))
      (make score type: 'after (literal "c")) (make link (literal "d")))
    (line "simple-page-sequence"
      (make simple-page-sequence
        left-footer: (literal "footer ") center-header: (literal "header ")
        (literal "content ") (page-number-sosofo)))
    (line "table"
      (make table
        (make table-part (row "one ") (row "two"))))
    (line "external-graphic, rule, character"
      (make external-graphic entity-system-id: "a.png") (make rule)
      (make character char: #\a))
    (line "fraction" (make fraction (literal "a")))))
</style-specification-body>
</style-specification>
</style-sheet>
