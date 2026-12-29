<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet><style-specification><style-specification-body>

(root
  (make simple-page-sequence
    page-width: 100mm page-height: 60mm
    left-margin: 10mm top-margin: 10mm
    font-family-name: "Arial"
    (process-children)))
(element p
  (make paragraph (process-children)))

</style-specification-body></style-specification></style-sheet>
