<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>

<style-specification id="bare"><style-specification-body>
(root (sosofo-append
        (make simple-page-sequence
          font-size: 20pt
          (literal "Title"))
        (make simple-page-sequence
          (literal "Text"))))
</style-specification-body></style-specification>

<style-specification id="held"><style-specification-body>
(root (make sequence
        (make simple-page-sequence
          font-size: 20pt
          (literal "Title"))
        (make simple-page-sequence
          (literal "Text"))))
</style-specification-body></style-specification>

</style-sheet>
