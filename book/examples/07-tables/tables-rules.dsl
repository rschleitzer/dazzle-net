<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(define (page content)
  (make simple-page-sequence
    page-width: 300pt page-height: 400pt
    left-margin: 50pt right-margin: 50pt top-margin: 50pt bottom-margin: 50pt
    content))

(root
  (page
    (make display-group
      (make rule)
      (make rule length: 40pt line-thickness: 2pt space-before: 10pt)
      (make rule length: 40pt space-before: 10pt display-alignment: 'end)
      (make rule space-before: 10pt start-indent: 20pt end-indent: 30pt
                 line-dash: (list 0pt 4pt 2pt))
      (make rule length: 300pt space-before: 10pt)
      (make rule line-thickness: 0pt space-before: 10pt)
      ; in a paragraph
      (make paragraph start-indent: 20pt
        (literal "one")
        (make rule orientation: 'horizontal length: 40pt)
        (literal "two"))
      ; these are not drawn
      (make rule orientation: 'vertical length: 40pt)
      (make paragraph
        (literal "a")
        (make rule orientation: 'escapement length: 40pt)
        (literal "b")))))
</style-specification-body>
</style-specification>
</style-sheet>
