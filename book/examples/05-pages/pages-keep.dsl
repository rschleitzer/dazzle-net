<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(define (page content)
  (make simple-page-sequence
    page-width: 300pt page-height: 140pt
    left-margin: 40pt right-margin: 40pt top-margin: 40pt bottom-margin: 40pt
    content))
(define (line text) (make paragraph (literal text)))
(define (heading text) (make paragraph keep-with-next?: #t (literal text)))

(root
  (page
    (make sequence
      (line "first") (line "second") (line "third") (line "fourth")
      (heading "A heading")
      (line "its text")
      (make display-group keep-with-next?: #t
        break-before: 'page
        (line "first") (line "second") (line "third") (line "fourth")
        (line "a line in a group"))
      (line "the next block"))))
</style-specification-body>
</style-specification>
</style-sheet>
