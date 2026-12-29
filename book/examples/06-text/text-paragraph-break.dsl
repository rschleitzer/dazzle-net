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
      (make paragraph first-line-start-indent: 12pt quadding: 'justify
        (literal "The first text of the paragraph is long enough"
                 " for two of its lines.")
        (make paragraph-break space-before: 20pt)
        (literal "The second."))
      (make paragraph (literal "Another paragraph.")))))
</style-specification-body>
</style-specification>
</style-sheet>
