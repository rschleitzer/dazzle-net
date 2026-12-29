<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(declare-flow-object-class entity
  "UNREGISTERED::James Clark//Flow Object Class::entity")
(declare-flow-object-class directory
  "UNREGISTERED::Dazzle//Flow Object Class::directory")
(declare-flow-object-class formatting-instruction
  "UNREGISTERED::James Clark//Flow Object Class::formatting-instruction")

(define (line #!rest strings)
  (make formatting-instruction
    data: (string-append (apply string-append strings) "\U-000D;")))

(define (name-of node)
  (attribute-string "name" node))

(define (children-named name)
  (select-elements (children (current-node)) name))

(define (field-type field)
  (case (attribute-string "type" field)
    (("text") "string")
    (("number") "int")
    (("money") "decimal")
    (("date") "DateOnly")
    (("ref") (if (many? field)
                 (string-append "List<" (attribute-string "of" field) ">")
                 (attribute-string "of" field)))))

(define (many? field)
  (equal? (attribute-string "many" field) "yes"))

(define (initial field)
  (case (attribute-string "type" field)
    (("text") " = \"\";")
    (("ref") (if (many? field) " = [];" " = new();"))
    (else "")))

(define (white? c)
  (let ((code (char->integer c)))
    (or (= code 32) (= code 13) (= code 10) (= code 9))))

(define (one-line text)
  (let loop ((rest (string->list text)) (out '()) (gap #f))
    (cond ((null? rest) (list->string (reverse out)))
          ((white? (car rest)) (loop (cdr rest) out (not (null? out))))
          (else (loop (cdr rest)
                      (cons (car rest) (if gap (cons #\space out) out))
                      #f)))))

(element model
  (make directory path: "step2"
    (process-children)))

(element record
  (make entity system-id: (string-append (name-of (current-node)) ".cs")
    (process-node-list (children-named "doc"))
    (line "public class " (name-of (current-node)))
    (line "{")
    (process-node-list (children-named "field"))
    (line "}")))

(element doc
  (line "// " (one-line (data (current-node)))))

(element field
  (line "    public " (field-type (current-node))
        " " (name-of (current-node)) " { get; set; }"
        (initial (current-node))))
</style-specification-body>
</style-specification>
</style-sheet>
