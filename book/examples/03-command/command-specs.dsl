<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification id="short" use="common"><style-specification-body>
(root (say "short"))
</style-specification-body></style-specification>
<style-specification id="long" use="common"><style-specification-body>
(root (say "long"))
</style-specification-body></style-specification>
<style-specification id="common"><style-specification-body>
(declare-flow-object-class entity
  "UNREGISTERED::James Clark//Flow Object Class::entity")
(define (say what)
  (make entity system-id: "command-specs.txt"
    (literal "the " what " one
")))
</style-specification-body></style-specification>
</style-sheet>
