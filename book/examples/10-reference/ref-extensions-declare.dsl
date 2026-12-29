<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(declare-characteristic letter-spacing
  "UNREGISTERED::Dazzle//Characteristic::letter-spacing" 0pt)
(declare-characteristic wide
  "UNREGISTERED::Dazzle//Characteristic::letter-spacing" 0pt)
(declare-characteristic misspelt
  "UNREGISTERED::Dazzle//Characteristic::leter-spacing" 0pt)

(root
  (make simple-page-sequence
    page-width: 300pt page-height: 160pt
    left-margin: 40pt right-margin: 40pt top-margin: 40pt bottom-margin: 40pt
    (make paragraph (literal "abcdef"))
    (make paragraph letter-spacing: 5pt (literal "abcdef"))
    (make paragraph wide: 5pt (literal "abcdef"))
    (make paragraph misspelt: 5pt (literal "abcdef"))
    (make paragraph undeclared: 5pt (literal "abcdef"))
    (make paragraph letter-spacing: "5pt" (literal "abcdef"))))
</style-specification-body>
</style-specification>
</style-sheet>
