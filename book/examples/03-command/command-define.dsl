<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet><style-specification><style-specification-body>

(define version "0.1")
(define draft #f)
(define columns 1)

(root
  (literal "version " version
           (if draft ", a draft" ", final")
           ", columns: " (number->string columns)
           "\U-000D;"))

</style-specification-body></style-specification></style-sheet>
