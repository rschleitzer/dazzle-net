<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(define (three)
  (sosofo-append (literal "one") (make paragraph-break)
                 (literal "two") (make paragraph-break) (literal "three")))
(define (page spacing below)
  (make simple-page-sequence
    page-width: 300pt page-height: 90pt
    top-margin: 20pt bottom-margin: 20pt left-margin: 50pt right-margin: 50pt
    (make paragraph line-spacing: spacing min-post-line-spacing: below
      (three))))
(root
  (sosofo-append (page 18pt 8pt) (page 18pt #f)))
</style-specification-body>
</style-specification>
</style-sheet>
