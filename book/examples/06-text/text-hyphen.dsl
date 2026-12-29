<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(declare-characteristic hyphenation-zone
  "UNREGISTERED::Dazzle//Characteristic::hyphenation-zone" 0pt)
(declare-characteristic hyphenation-next-char?
  "UNREGISTERED::Dazzle//Characteristic::hyphenation-next-char?" #f)
(declare-characteristic hyphenation-stretch
  "UNREGISTERED::Dazzle//Characteristic::hyphenation-stretch" 0)

(define (page content)
  (make simple-page-sequence
    page-width: 300pt page-height: 400pt
    left-margin: 50pt right-margin: 50pt top-margin: 20pt bottom-margin: 20pt
    content))

(define word
  (string-append "in\U-00AD;com\U-00AD;pre\U-00AD;hen\U-00AD;"
                 "si\U-00AD;bil\U-00AD;i\U-00AD;ties"))
(define (text) (literal word " " word " " word " " word))
(root
  (page
    (make display-group end-indent: 62pt
      (make paragraph (text))
      (make paragraph space-before: 6pt hyphenation-ladder-count: 1 (text))
      (make paragraph space-before: 6pt hyphenation-zone: 50pt (text))
      (make paragraph space-before: 6pt hyphenation-next-char?: #t (text))
      (make paragraph space-before: 6pt quadding: 'justify
          hyphenation-stretch: 3000
        (literal "a few words before the " word " word"))
      (make paragraph space-before: 6pt quadding: 'justify
          hyphenation-stretch: 4000
        (literal "a few words before the " word " word")))))
</style-specification-body>
</style-specification>
</style-sheet>
