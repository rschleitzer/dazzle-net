<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">

(define words '(
(element "a")
(root "b")
))

(root
(let (
(id "of the text")
(mode #\()
)
(make simple-page-sequence
(make paragraph
(literal id (string mode) ")" (cadr (car words)))))))
