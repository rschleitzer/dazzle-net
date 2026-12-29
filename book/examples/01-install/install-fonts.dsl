<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet><style-specification><style-specification-body>

(root
  (make simple-page-sequence
    (process-children)))

(element p
  (make paragraph
    font-family-name: (attribute-string "font")
    font-weight: (if (attribute-string "bold") 'bold 'medium)
    font-posture: (if (attribute-string "italic") 'italic 'upright)
    (literal (attribute-string "font"))))

</style-specification-body></style-specification></style-sheet>
