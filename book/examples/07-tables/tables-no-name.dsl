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
    (make external-graphic display?: #t
      entity-system-id: (attribute-string "file"))))
</style-specification-body>
</style-specification>
</style-sheet>
