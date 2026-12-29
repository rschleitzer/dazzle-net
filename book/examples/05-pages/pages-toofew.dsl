<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(define-page-model only
  (width 300pt) (height 200pt)
  (region (x-origin 40pt) (y-origin 40pt) (width 220pt) (height 120pt)))

(element report
  (make page-sequence
    initial-page-models: (list only)
    (process-children)))

(element chapter (make display-group break-before: 'page (process-children)))
(element title (make paragraph (process-children)))
(element para (make paragraph (process-children)))
</style-specification-body>
</style-specification>
</style-sheet>
