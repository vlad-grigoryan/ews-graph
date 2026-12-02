"""exchangelib (EWS) vs ewsgraph (Graph) on one mailbox. Wave 3, stream T4.

How to run it, and why it stops working on 1 April 2027: see the docstring of compare.py.

- scenarios.py: the read-only steps, as data (add new ones there)
- normalize.py: turns the items/folders/counts of either library into comparable plain values
- diffing.py:   the comparison of one step and the text report
- compare.py:   the runner, the two accounts and the command line
"""
