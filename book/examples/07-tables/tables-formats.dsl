<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification>
<style-specification-body>
(define (page content)
  (make simple-page-sequence
    page-width: 300pt page-height: 400pt
    left-margin: 50pt right-margin: 50pt top-margin: 50pt bottom-margin: 50pt
    content))

(define (picture name)
  (make paragraph
    (make external-graphic entity-system-id: name max-height: 16pt)
    (literal name)))

(root
  (page
    (make display-group
      (picture "rgb.png")
      (picture "gray.png")
      (picture "palette.png")
      (picture "alpha.png")
      (picture "interlaced.png")
      (picture "picture.jpg")
      (picture "picture.bmp")
      (picture "picture.pdf")
      (picture "deep.png")
      (picture "picture.gif")
      (picture "picture.tif")
      (picture "picture.svg")
      (picture "nothing.png"))))
</style-specification-body>
</style-specification>
</style-sheet>
