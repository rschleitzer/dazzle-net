<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(define text
  (string-append "Some words of a paragraph that is set in lines because"
                 " it is long enough for that, and justified."))
(root
  (make simple-page-sequence
    page-width: 300pt page-height: 200pt
    left-margin: 50pt right-margin: 50pt top-margin: 20pt bottom-margin: 20pt
    quadding: 'justify
    (make paragraph (literal text))
    (make paragraph hyphenate?: #t language: "EN" kern?: #t
      last-line-quadding: 'justify last-line-end-indent: 50pt
      widow-count: 5 hanging-punct?: #t
      (literal text))
    (make box box-type: 'both line-thickness: 2pt
      (make paragraph (literal "in a box")))))
</style-specification-body>
</style-specification>
</style-sheet>
