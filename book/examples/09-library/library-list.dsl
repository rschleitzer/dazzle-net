<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(define heading "To whom it may concern")

(element letter
  (make simple-page-sequence
    page-width: 148mm
    page-height: 105mm
    left-margin: 20mm
    top-margin: 20mm
    font-family-name: "Arial"
    font-size: 11pt
    line-spacing: 14pt
    (make paragraph
      font-weight: 'bold
      (literal heading))
    (make paragraph
      (literal (cadr '("first" "second" "third"))
               ": "
               (apply string-append (map (lambda (s) (string-append "[" s "]"))
                                         '("a" "b")))))))
</style-specification-body>
</style-specification>
</style-sheet>
