<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(define-page-model wide
  (width 200pt) (height 100pt)
  (region (x-origin 20pt) (y-origin 50pt) (width 160pt) (height 24pt)))
(define-page-model narrow
  (width 200pt) (height 100pt)
  (region (x-origin 20pt) (y-origin 20pt) (width 60pt) (height 60pt)))

(root
  (make page-sequence font-family-name: "Arial"
    initial-page-models: (list wide) repeat-page-models: (list narrow)
    (make paragraph
      (literal "one two three four five six seven eight nine ten eleven twelve "
               "thirteen fourteen fifteen sixteen seventeen eighteen nineteen"))
    (make paragraph (literal "one two three four five six"))))
</style-specification-body>
</style-specification>
</style-sheet>
