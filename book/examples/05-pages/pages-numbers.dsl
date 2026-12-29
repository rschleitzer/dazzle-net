<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(element report
  (make sequence
    (make simple-page-sequence
      page-width: 300pt page-height: 200pt page-number-format: "i"
      center-footer: (page-number-sosofo)
      (make paragraph (literal "A Report")))
    (make simple-page-sequence
      page-width: 300pt page-height: 200pt page-number-format: "1"
      center-footer: (page-number-sosofo)
      (with-mode contents (process-children))
      (process-children))))

(mode contents
  (element chapter
    (make paragraph
      (literal (attribute-string "id") " ")
      (current-node-page-number-sosofo))))

(element chapter (make display-group break-before: 'page (process-children)))
(element title (make paragraph (process-children)))
(element para (make paragraph (process-children)))
</style-specification-body>
</style-specification>
</style-sheet>
