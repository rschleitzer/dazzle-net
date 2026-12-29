<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(declare-characteristic letter-spacing
  "UNREGISTERED::Dazzle//Characteristic::letter-spacing" 0pt)
(declare-characteristic text-line-height
  "UNREGISTERED::Dazzle//Characteristic::text-line-height" 0pt)
(declare-characteristic text-descent
  "UNREGISTERED::Dazzle//Characteristic::text-descent" 0pt)
(declare-characteristic line-height-factor
  "UNREGISTERED::Dazzle//Characteristic::line-height-factor" 0)
(declare-characteristic justify-squeeze
  "UNREGISTERED::Dazzle//Characteristic::justify-squeeze" 0)
(declare-characteristic justify-squeeze-word
  "UNREGISTERED::Dazzle//Characteristic::justify-squeeze-word" 0)
(declare-characteristic justify-squeeze-hyphen
  "UNREGISTERED::Dazzle//Characteristic::justify-squeeze-hyphen" 0)
(declare-characteristic hyphenation-zone
  "UNREGISTERED::Dazzle//Characteristic::hyphenation-zone" 0pt)
(declare-characteristic hyphenation-zone-space?
  "UNREGISTERED::Dazzle//Characteristic::hyphenation-zone-space?" #f)
(declare-characteristic hyphenation-zone-indent?
  "UNREGISTERED::Dazzle//Characteristic::hyphenation-zone-indent?" #f)
(declare-characteristic hyphenation-stretch
  "UNREGISTERED::Dazzle//Characteristic::hyphenation-stretch" 0)
(declare-characteristic hyphenation-next-char?
  "UNREGISTERED::Dazzle//Characteristic::hyphenation-next-char?" #f)
(declare-characteristic grows-line?
  "UNREGISTERED::Dazzle//Characteristic::grows-line?" #t)
(declare-characteristic min-row-height
  "UNREGISTERED::Dazzle//Characteristic::min-row-height" 0pt)
(declare-characteristic row-height
  "UNREGISTERED::Dazzle//Characteristic::row-height" 0pt)
(declare-characteristic column-set
  "UNREGISTERED::Dazzle//Characteristic::column-set" "")
(declare-characteristic balance-columns?
  "UNREGISTERED::Dazzle//Characteristic::balance-columns?" #f)
(declare-characteristic first-page-top-margin
  "UNREGISTERED::Dazzle//Characteristic::first-page-top-margin" 0pt)
(declare-characteristic first-page-bottom-margin
  "UNREGISTERED::Dazzle//Characteristic::first-page-bottom-margin" 0pt)

(define (line text) (make paragraph (literal text)))
(define syllables
  "in\U-00AD;com\U-00AD;pre\U-00AD;hen\U-00AD;si\U-00AD;bil\U-00AD;i\U-00AD;ties")
(define words (literal "a word " syllables))

(root
  (make simple-page-sequence
    page-width: 300pt page-height: 200pt
    left-margin: 40pt right-margin: 40pt top-margin: 40pt bottom-margin: 40pt
    first-page-top-margin: 90pt first-page-bottom-margin: 60pt
    (line "the first page")
    (make display-group break-before: 'page
      column-set: "0 100 20 100" balance-columns?: #t
      (line "one") (line "two") (line "three") (line "four") (line "five"))
    (make display-group column-set: "30 160" space-before: 6pt
      (line "one column, 30pt further in"))
    (make display-group break-before: 'page end-indent: 125pt
      (make paragraph hyphenation-zone: 63pt words)
      (make paragraph hyphenation-zone: 63pt hyphenation-zone-space?: #t words)
      (make paragraph start-indent: 5pt hyphenation-zone: 60pt words)
      (make paragraph start-indent: 5pt
        hyphenation-zone: 60pt hyphenation-zone-indent?: #t words))))
</style-specification-body>
</style-specification>
</style-sheet>
