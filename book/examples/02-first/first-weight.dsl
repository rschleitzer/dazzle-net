<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet><style-specification><style-specification-body>

; one place for a measure that is used twice
(define body-size 11pt)

(element memo
  (make simple-page-sequence
    page-width: 148mm
    page-height: 105mm
    left-margin: 20mm
    right-margin: 20mm
    top-margin: 20mm
    bottom-margin: 20mm
    font-family-name: "Times New Roman"
    font-size: body-size
    line-spacing: 14pt
    right-header: (literal (attribute-string "date"))
    center-footer: (page-number-sosofo)
    (process-children)))

(element title
  (make paragraph
    font-size: (* 1.5 body-size)
    font-wieght: 'bold
    line-spacing: 20pt
    space-after: 6pt
    (process-children)))

(element para
  (make paragraph
    space-before: 6pt
    (process-children)))

(element emph
  (make sequence
    font-posture: 'italic
    (process-children)))

</style-specification-body></style-specification></style-sheet>
