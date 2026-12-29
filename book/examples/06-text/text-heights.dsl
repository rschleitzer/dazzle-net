<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(declare-characteristic text-line-height
  "UNREGISTERED::Dazzle//Characteristic::text-line-height" 0pt)
(declare-characteristic text-descent
  "UNREGISTERED::Dazzle//Characteristic::text-descent" 0pt)
(declare-characteristic line-height-factor
  "UNREGISTERED::Dazzle//Characteristic::line-height-factor" 0)

(define (page content)
  (make simple-page-sequence
    page-width: 300pt page-height: 400pt
    left-margin: 50pt right-margin: 50pt top-margin: 20pt bottom-margin: 20pt
    content))

(define (lines)
  (sosofo-append (literal "one") (make paragraph-break) (literal "two")))
(root
  (page
    (make display-group
      (make paragraph (lines))
      (make paragraph space-before: 10pt min-leading: 0pt
        text-line-height: 20pt text-descent: 6pt (lines))
      (make paragraph space-before: 10pt line-height-factor: 1500 (lines)))))
</style-specification-body>
</style-specification>
</style-sheet>
