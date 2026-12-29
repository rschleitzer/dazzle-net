<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(define (page content)
  (make simple-page-sequence
    page-width: 300pt page-height: 400pt
    left-margin: 50pt right-margin: 50pt top-margin: 50pt bottom-margin: 50pt
    content))

(define (picture name)
  (make external-graphic display?: #t entity-system-id: name))

(root
  (page
    (make display-group
      (make paragraph (literal "one"))
      (picture "tables-names-pictures/red.png")
      (make paragraph (literal "two"))
      (picture "red.png")
      (make paragraph (literal "three"))
      (picture "https://example.org/red.png")
      (make paragraph (literal "four")))))
</style-specification-body>
</style-specification>
</style-sheet>
