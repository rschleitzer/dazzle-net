<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN" [
<!ENTITY dazy.dsl SYSTEM "../docbook/dsssl/dazy.dsl" CDATA DSSSL>
]>
<!--
    dazzle-net-book.dsl: the stylesheet The dazzle-net Book is set with, a stylesheet
    over the dazy stylesheets for DocBook. It says again the few things
    these books want otherwise, and nothing else. The document is a set
    of three books, and each is set to a file of its own by naming it
    for the run:
      dazzle -t pdf -V '(define %set-book% "book-user")' -d style/dazzle-net-book.dsl ...
-->
<style-sheet>
<style-specification use="dazy">
<style-specification-body>

;; The contents name chapters and their sections, not what is in those.
(define %toc-section-depth% 1)

;; The front of a title page says what kind of book this is, the back
;; what it is about; both lists in the order they are written here, and
;; the title page of the set as that of each of its books.
(define %titlepage-in-info-order% #f)
(define (book-titlepage-recto-elements)
  '("title" "subtitle" "releaseinfo"))
(define (book-titlepage-verso-elements)
  '("title" "abstract"))
(define (set-titlepage-recto-elements) (book-titlepage-recto-elements))
(define (set-titlepage-verso-elements) (book-titlepage-verso-elements))

</style-specification-body>
</style-specification>
<external-specification id="dazy" document="dazy.dsl">
</style-sheet>
