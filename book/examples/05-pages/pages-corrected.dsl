<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">

(define (line text) (make paragraph (literal text)))

(root
  (make simple-page-sequence
    page-width: 300pt page-height: 140pt
    left-margin: 40pt right-margin: 40pt top-margin: 40pt bottom-margin: 40pt
    (line "first") (line "second") (line "third")
    (make paragraph
      keep-with-next?: #t space-after: 10pt
      (literal "A heading"))
    (line "its text")))
