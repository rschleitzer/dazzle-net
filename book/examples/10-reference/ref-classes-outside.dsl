<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(root
  (make simple-page-sequence
    (make paragraph (process-children))))

(element table-part (make table-part (literal "content")))
(element table-row (make table-row (literal "content")))
(element table-cell (make table-cell (literal "content")))
(element table-column (make table-column))
</style-specification-body>
</style-specification>
</style-sheet>
