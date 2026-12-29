<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(root
  (make simple-page-sequence
    (make paragraph font-size: (/ (inherited-page-width) 50)
      (literal "a   b"))
    (make paragraph
      input-whitespace-treatment: (inherited-input-whitespace-treatment)
      (literal "a   b"))
    (make paragraph start-indent: (inherited-left-margin)
      (literal "a   b"))))
</style-specification-body>
</style-specification>
</style-sheet>
