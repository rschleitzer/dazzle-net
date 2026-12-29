<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(define (page content)
  (make simple-page-sequence
    page-width: 300pt page-height: 400pt
    left-margin: 50pt right-margin: 50pt top-margin: 20pt bottom-margin: 20pt
    content))

(root
  (page
    (make display-group
      (make paragraph
        (literal "Fonts ") (make leader (literal " .")) (literal " 12"))
      (make paragraph
        (literal "Lines ") (make leader (empty-sosofo)) (literal " 7"))
      (make paragraph
        (literal "Rules ")
        (make leader font-size: 6pt (literal "-") (literal "x"))
        (literal " 9"))
      (make paragraph
        (literal "a") (make leader (literal " ")) (literal "b")
        (make leader (literal " ")) (literal "c"))
      (make paragraph (make leader)))))
</style-specification-body>
</style-specification>
</style-sheet>
