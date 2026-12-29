<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN" [
<!ENTITY supply.dsl SYSTEM "docbook-supply.dsl" CDATA DSSSL>
<!ENTITY outfit.dsl SYSTEM "docbook/dsssl/dazy.dsl" CDATA DSSSL>
]>
<style-sheet>
<style-specification use="supply outfit">
<style-specification-body>
;; Footnotes stand behind their chapter, not at the foot of the page.
(define bop-footnotes #f)
</style-specification-body>
</style-specification>
<external-specification id="supply" document="supply.dsl">
<external-specification id="outfit" document="outfit.dsl">
</style-sheet>
