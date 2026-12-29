<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet><style-specification><style-specification-body>

(root (make simple-page-sequence
        (make paragraph
          (literal (apply string-append
                          (map (lambda (word) (string-append word "."))
                               '("one" "two")))))))

</style-specification-body></style-specification></style-sheet>
