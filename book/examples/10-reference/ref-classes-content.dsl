<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(define (page content)
  (make simple-page-sequence
    page-width: 300pt page-height: 600pt
    left-margin: 20pt right-margin: 20pt top-margin: 20pt bottom-margin: 20pt
    content))

; without content of its own a flow object has the children of the node
(root
  (page
    (make display-group
      (make paragraph (literal "sequence: ") (make sequence))
      (make paragraph (literal "anchor: ") (make anchor))
      (make paragraph (literal "anchor: ") (make anchor (empty-sosofo))))))
</style-specification-body>
</style-specification>
</style-sheet>
