<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(define (page content)
  (make simple-page-sequence
    page-width: 300pt page-height: 400pt
    left-margin: 50pt right-margin: 50pt top-margin: 20pt bottom-margin: 20pt
    content))

(define line "The quick brown fox jumps over the lazy dog and runs away.")
(define (set how)
  (make paragraph quadding: how space-after: 6pt (literal line)))
(root
  (page
    (make display-group
      (set 'start) (set 'end) (set 'center) (set 'justify)
      (make paragraph start-indent: 20pt end-indent: 40pt
        first-line-start-indent: -10pt
        (literal line)))))
</style-specification-body>
</style-specification>
</style-sheet>
