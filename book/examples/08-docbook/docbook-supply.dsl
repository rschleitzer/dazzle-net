<!DOCTYPE style-sheet PUBLIC "-//James Clark//DTD DSSSL Style Sheet//EN">
<style-sheet>
<style-specification id="supply">
<style-specification-body>
;; Indents that can be computed with.
(declare-initial-value start-indent (* 1 0pt))
(declare-initial-value end-indent (* 1 0pt))

;; The nodes before a node among its siblings, for preced.
(define (nodes-before nd)
  (let loop ((rest (children (parent nd))) (before (empty-node-list)))
    (if (or (node-list-empty? rest)
            (node-list=? (node-list-first rest) nd))
        before
        (loop (node-list-rest rest)
              (node-list before (node-list-first rest))))))

;; Procedures of the standard that the engine does not have.
(define (quotient a b) (floor (/ a b)))
(define (modulo a b) (- a (* b (floor (/ a b)))))
(define (remainder a b) (modulo a b))

(define (expt base n)
  (if (= n 0) 1 (* base (expt base (- n 1)))))

(define (list-tail items n)
  (if (= n 0) items (list-tail (cdr items) (- n 1))))

(define (assoc key pairs)
  (cond ((null? pairs) #f)
        ((equal? key (car (car pairs))) (car pairs))
        (else (assoc key (cdr pairs)))))

;; For two names, which is all the outfit asks: the number of nd among the
;; elements of its name since the last start of the first name.
(define (element-number-list names nd)
  (let* ((in (ancestor (car names) nd))
         (first (node-list-first
                  (select-elements (descendants in) (cadr names)))))
    (list (element-number in)
          (+ 1 (- (element-number nd) (element-number first))))))
</style-specification-body>
</style-specification>
</style-sheet>
