<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(root
  (make simple-page-sequence
    page-width: 300pt page-height: 200pt
    left-margin: 50pt right-margin: 50pt top-margin: 20pt bottom-margin: 20pt
    (make paragraph justify-spread?: #t (literal "one"))
    (make paragraph break-before: #f (literal "two"))
    (make paragraph start-indent: "10pt" (literal "three"))
    (make paragraph quadding: 'middle (literal "four"))
    (make paragraph quadding: 'after start-ident: 10pt (literal "five"))
    (make paragraph start-indent: 10000 (literal "six"))))
</style-specification-body>
</style-specification>
</style-sheet>
