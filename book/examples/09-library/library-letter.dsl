<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(define salutation-size 14pt)

(element letter
  (make simple-page-sequence
    page-width: 148mm
    page-height: 105mm
    left-margin: 20mm
    right-margin: 20mm
    top-margin: 20mm
    bottom-margin: 20mm
    font-family-name: "Arial"
    font-size: 11pt
    line-spacing: 14pt
    (process-children)))

(element para
  (make paragraph
    space-after: 8pt
    font-size: (if (first-sibling?) salutation-size 11pt)
    (process-children)))
</style-specification-body>
</style-specification>
</style-sheet>
