"""
Subdocuments are not supported in PPTX templating.

Use multiple slides or layouts and populate via context.
"""


class Subdoc(object):
    def __init__(self, *args, **kwargs):
        raise NotImplementedError(
            "Subdoc is not supported in pptxtpl. Structure your slides in the template instead."
        )
