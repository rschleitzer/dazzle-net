<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(declare-flow-object-class entity
  "UNREGISTERED::James Clark//Flow Object Class::entity")
(declare-flow-object-class element
  "UNREGISTERED::James Clark//Flow Object Class::element")
(declare-flow-object-class formatting-instruction
  "UNREGISTERED::James Clark//Flow Object Class::formatting-instruction")

(define (escaped text)
  (apply string-append
         (map (lambda (c)
                (case c
                  ((#\&) "&#38;amp;")
                  ((#\<) "&#38;lt;")
                  ((#\") "&#38;quot;")
                  (else (string c))))
              (string->list text))))

(define (start-tag name #!rest attributes)
  (let loop ((rest attributes) (tag (string-append "<" name)))
    (if (null? rest)
        (make formatting-instruction data: (string-append tag ">"))
        (loop (cddr rest)
              (string-append tag " " (car rest)
                             "=\"" (escaped (cadr rest)) "\"")))))

(define (end-tag name)
  (make formatting-instruction
    data: (string-append "</" name ">\U-000D;")))

(element memo
  (make entity system-id: "generate-attributes.txt"
    (make element gi: "memo"
      attributes: (list (list "date" (attribute-string "date")))
      (literal "first way"))
    (start-tag "memo" "date" (attribute-string "date")
                      "title" (data (select-elements
                                      (children (current-node)) "subject")))
    (literal "second way")
    (end-tag "memo")))
</style-specification-body>
</style-specification>
</style-sheet>
