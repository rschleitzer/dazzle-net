<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(define (to address text)
  (make link destination: (sgml-document-address address "") (literal text)))

(root
  (make simple-page-sequence font-family-name: "Arial"
    page-width: 200pt page-height: 100pt
    left-margin: 20pt right-margin: 20pt top-margin: 20pt bottom-margin: 20pt
    (make paragraph
      (to "https://example.org/" "one") (to "https://example.org/" "two"))
    (make rule orientation: 'horizontal length: 100pt
      line-thickness: 2pt line-dash: '(0pt 6pt))
    (make rule orientation: 'horizontal length: 100pt space-before: 6pt
      line-thickness: 2pt line-dash: '(3pt 6pt 2pt))))
</style-specification-body>
</style-specification>
</style-sheet>
