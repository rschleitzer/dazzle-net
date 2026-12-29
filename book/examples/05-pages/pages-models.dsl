<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(define-page-model opening
  (width 300pt) (height 200pt)
  (region (x-origin 40pt) (y-origin 40pt) (width 220pt) (height 90pt)))

(define-page-model left
  (width 300pt) (height 200pt)
  (region (x-origin 60pt) (y-origin 40pt) (width 200pt) (height 130pt)
    (header (height 30pt)
      (generate (make paragraph (page-number-sosofo))))))

(define-page-model right
  (width 300pt) (height 200pt)
  (region (x-origin 40pt) (y-origin 40pt) (width 200pt) (height 130pt)
    (header (height 30pt)
      (generate (make paragraph quadding: 'end (page-number-sosofo))))
    (footer
      (generate (make paragraph space-before: (display-space 6pt conditional?: #f)
                  (literal "A Report"))))))

(element report
  (make page-sequence
    initial-page-models: (list opening)
    repeat-page-models: (list left right)
    (process-children)))

(element chapter (make display-group break-before: 'page (process-children)))
(element title (make paragraph (process-children)))
(element para (make paragraph (process-children)))
</style-specification-body>
</style-specification>
</style-sheet>
