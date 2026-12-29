<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(declare-characteristic justify-squeeze
  "UNREGISTERED::Dazzle//Characteristic::justify-squeeze" 0)
(declare-characteristic justify-squeeze-word
  "UNREGISTERED::Dazzle//Characteristic::justify-squeeze-word" 0)

(define (page content)
  (make simple-page-sequence
    page-width: 300pt page-height: 400pt
    left-margin: 50pt right-margin: 50pt top-margin: 20pt bottom-margin: 20pt
    content))

(define text "The quick brown fox jumps over the lazy dog and runs away.")
(root
  (page
    (make display-group quadding: 'justify end-indent: 3pt
      (make paragraph (literal text))
      (make paragraph space-before: 6pt justify-squeeze: 250 (literal text))
      (make paragraph space-before: 6pt justify-squeeze: 250
          justify-squeeze-word: 20
        (literal text)))))
</style-specification-body>
</style-specification>
</style-sheet>
