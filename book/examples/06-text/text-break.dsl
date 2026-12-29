<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(define (page content)
  (make simple-page-sequence
    page-width: 300pt page-height: 400pt
    left-margin: 50pt right-margin: 50pt top-margin: 20pt bottom-margin: 20pt
    content))

(root
  (page
    (make display-group
      (make paragraph
        (literal "At a space, and in a compound word after its hy-phen."))
      (make paragraph space-before: 6pt
        (literal "Not after the hyphen of a number such as 2026-12,"
                 " or -t, or a/b."))
      (make paragraph space-before: 6pt
        (literal "A no-break space holds the two words of "
                 "page\U-00A0;12 together."))
      (make paragraph space-before: 6pt
        (literal "A zero width space parts "
                 "/usr/share/dictionaries/\U-200B;american/english.words"
                 " here."))
      (make paragraph space-before: 6pt end-indent: 120pt
        (literal "An Incomprehensibilities word"))
      (make paragraph space-before: 6pt end-indent: 120pt
        (literal "Incomprehensibilities")))))
</style-specification-body>
</style-specification>
</style-sheet>
