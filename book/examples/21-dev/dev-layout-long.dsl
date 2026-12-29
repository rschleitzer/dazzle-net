<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(define (page content)
  (make simple-page-sequence
    font-family-name: "Arial"
    page-width: 200pt page-height: 100pt
    left-margin: 20pt right-margin: 20pt top-margin: 20pt bottom-margin: 20pt
    content))
(define (line text) (make paragraph (literal text)))

(element doc
  (page
    (make sequence
      (make paragraph end-indent: 150pt
        (process-node-list (element-with-id "one")))
      (line "the next"))))
(element p (process-children))
</style-specification-body>
</style-specification>
</style-sheet>
