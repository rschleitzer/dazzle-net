<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(define (page content)
  (make simple-page-sequence
    page-width: 300pt page-height: 160pt
    left-margin: 40pt right-margin: 40pt top-margin: 40pt bottom-margin: 40pt
    content))

(root
  (page
    (make sequence
      (make paragraph space-before: 10pt space-after: 12pt
        (literal "dropped at the top: 10pt before"))
      (make paragraph space-before: 8pt
        (literal "12pt after and 8pt before are 12pt"))
      (make paragraph break-before: 'page
        space-before: (display-space 10pt conditional?: #f)
        (literal "10pt that stay at the top")))))
</style-specification-body>
</style-specification>
</style-sheet>
