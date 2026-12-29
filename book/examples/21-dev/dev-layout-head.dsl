<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(define (page content)
  (make simple-page-sequence
    font-family-name: "Arial"
    page-width: 200pt page-height: 100pt
    left-margin: 20pt right-margin: 20pt top-margin: 20pt bottom-margin: 20pt
    content))
(define (line text) (make paragraph (literal text)))

(define (row text) (make table-row (make table-cell (line text))))
(define (head text) (make table-row label: 'header (make table-cell (line text))))
(define-column-set-model two
  (column-subset
    (column (x-origin 0pt) (width 70pt)) (column (x-origin 90pt) (width 70pt))))

(root
  (page
    (make sequence
      (line "one") (line "two") (line "three") (line "four")
      (make table (make table-part (head "Head") (row "row one") (row "row two")))
      (make paragraph break-before: 'page (literal "one"))
      (line "two") (line "three") (line "four")
      (make column-set-sequence column-set-model: two
        (make table (make table-part (head "Head") (row "row one") (row "row two")))))))
</style-specification-body>
</style-specification>
</style-sheet>
