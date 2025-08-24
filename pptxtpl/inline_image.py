"""
Inline images via text replacement are not supported for PPTX.

Use python-pptx API to add pictures programmatically in slide placeholders or shapes.
"""


class InlineImage(object):
    def __init__(self, *args, **kwargs):
        raise NotImplementedError(
            "InlineImage is not supported in pptxtpl. Add images via python-pptx instead."
        )
