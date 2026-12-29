<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(define (page content)
  (make simple-page-sequence
    page-width: 200pt page-height: 100pt
    left-margin: 20pt right-margin: 20pt top-margin: 20pt bottom-margin: 20pt
    content))
(define (cell text) (make table-cell (literal text)))

(define (row text) (make table-row (cell text)))

(root
  (page
    (make table
      (make table-part
        (make sequence label: 'header (row "header"))
        (row "1") (row "2")
        ; two rows held together by a cell
        (make table-row
          (make table-cell n-rows-spanned: 2 (literal "3 and 4"))
          (cell "3"))
        (row "4")
        (row "5")
        ; higher than a page
        (make table-row
          (make table-cell
            (make paragraph (literal "6"))
            (make paragraph (literal "6, second line"))
            (make paragraph (literal "6, third line"))
            (make paragraph (literal "6, fourth line"))
            (make paragraph (literal "6, fifth line"))
            (make paragraph (literal "6, sixth line"))
            (make paragraph (literal "6, seventh line"))))
        (row "7")))))
</style-specification-body>
</style-specification>
</style-sheet>
