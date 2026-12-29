<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(define (page content)
  (make simple-page-sequence
    page-width: 300pt page-height: 400pt
    left-margin: 50pt right-margin: 50pt top-margin: 20pt bottom-margin: 20pt
    content))

(define (scored how) (make score type: how (literal "one two")))
(define (field where content)
  (make paragraph
    (literal "on: ")
    (make score type: 'after
      (make line-field field-width: 60pt field-align: where content))))
(root
  (page
    (make display-group
      (make paragraph (scored 'after))
      (make paragraph (scored 'through))
      (make paragraph (scored 'before))
      (make paragraph (scored 4pt))
      (make paragraph score-spaces?: #f (scored 'after))
      (make paragraph (scored #\=))
      (make paragraph line-dash: (list 0pt 3pt 2pt) (scored 'after))
      (make paragraph line-thickness: 3pt (scored 'after))
      (field 'start (empty-sosofo))
      (field 'end (literal "field"))
      (field 'start (literal "field")))))
</style-specification-body>
</style-specification>
</style-sheet>
