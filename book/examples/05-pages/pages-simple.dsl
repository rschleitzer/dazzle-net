<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(define if-first-page
  (external-procedure "UNREGISTERED::James Clark//Procedure::if-first-page"))
(define if-front-page
  (external-procedure "UNREGISTERED::James Clark//Procedure::if-front-page"))

(element report
  (make simple-page-sequence
    page-width: 300pt page-height: 200pt
    left-margin: 40pt right-margin: 40pt
    top-margin: 50pt bottom-margin: 40pt
    header-margin: 20pt footer-margin: 15pt
    left-header: (if-first-page (empty-sosofo)
                   (if-front-page (empty-sosofo) (page-number-sosofo)))
    center-header: (if-first-page (empty-sosofo) (literal "A Report"))
    right-header: (if-first-page (empty-sosofo)
                    (if-front-page (page-number-sosofo) (empty-sosofo)))
    center-footer: (if-first-page (literal "Not for sale") (empty-sosofo))
    (process-children)))

(element chapter (make display-group break-before: 'page (process-children)))
(element title (make paragraph font-size: 14pt line-spacing: 16pt space-after: 6pt
                 (process-children)))
(element para (make paragraph (process-children)))
</style-specification-body>
</style-specification>
</style-sheet>
