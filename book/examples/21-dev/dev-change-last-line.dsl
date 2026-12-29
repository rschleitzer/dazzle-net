<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet><style-specification><style-specification-body>

(define text "The tide comes in twice a day and goes out twice a day.")

(root (make simple-page-sequence
        page-width: 220pt
        page-height: 300pt
        left-margin: 20pt
        right-margin: 20pt
        quadding: 'justify
        (make paragraph
          (literal text))
        (make paragraph
          last-line-quadding: 'end
          (literal text))
        (make table
          (make table-part
            content-map: '((head header))
            (make table-row
              label: 'head
              (make table-cell
                (make paragraph
                  last-line-quadding: 'center
                  (literal text))))))))

</style-specification-body></style-specification></style-sheet>
