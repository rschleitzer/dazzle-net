<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(define (page content)
  (make simple-page-sequence
    page-width: 300pt page-height: 400pt
    left-margin: 50pt right-margin: 50pt top-margin: 20pt bottom-margin: 20pt
    content))

(define (field where text)
  (make line-field field-width: 40pt field-align: where (literal text)))
(root
  (page
    (make display-group
      (make paragraph (field 'start "a") (literal "behind"))
      (make paragraph (field 'center "a") (literal "behind"))
      (make paragraph (field 'end "a") (literal "behind"))
      (make paragraph
        (field 'start "wider than its field") (literal "behind")))))
</style-specification-body>
</style-specification>
</style-sheet>
