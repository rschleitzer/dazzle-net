<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(define rgb
  (color-space "ISO/IEC 10179:1996//Color-Space Family::Device RGB"))
(define (page content)
  (make simple-page-sequence
    page-width: 300pt page-height: 400pt
    left-margin: 50pt right-margin: 50pt top-margin: 20pt bottom-margin: 20pt
    content))

(root
  (page
    (make display-group
      (make paragraph
        (literal "See ")
        (make link
          destination: (sgml-document-address "https://example.org/" "")
          (make sequence color: (color rgb 0 0 0.75)
            (make score type: 'after
              (literal "a place on the net, on two lines of the page"))))
        (literal "."))
      (make paragraph
        (make link destination: (current-node-address)
          (literal "a place in the document")))
      (make paragraph
        (make link destination: #f (literal "no place"))))))
</style-specification-body>
</style-specification>
</style-sheet>
