"""
Created : 2021-07-30

Adapted for PPTX: generate PowerPoint XML (a:r, a:t, a:rPr).
"""
try:
    from html import escape
except ImportError:
    from cgi import escape


class RichText(object):
    """Generate PPTX rich text runs to be injected by Jinja rendering.

    Returned XML is suitable to be concatenated inside existing <a:p> paragraphs.
    """

    def __init__(self, text=None, **text_prop):
        self.xml = ""
        if text is not None:
            self.add(text, **text_prop)

    def _map_underline(self, underline):
        mapping = {
            "single": "sng",
            "double": "dbl",
            "thick": "thick",
            "dotted": "dotted",
            "dash": "dash",
            "dotDash": "dotDash",
            "dotDotDash": "dotDotDash",
            "wave": "wavy",
        }
        return mapping.get(underline, "sng")

    def add(
        self,
        text,
        style=None,  # unused in PPTX
        color=None,
        highlight=None,  # not supported in PPTX runs, ignored
        size=None,  # in points; converted to 1/100 pt
        subscript=None,
        superscript=None,
        bold=False,
        italic=False,
        underline=False,
        strike=False,
        font=None,
        url_id=None,
        rtl=False,
        lang=None,
    ):
        if isinstance(text, RichText):
            self.xml += text.xml
            return

        if not isinstance(text, (str, bytes)):
            text = str(text)
        if not isinstance(text, str):
            text = text.decode("utf-8", errors="ignore")
        text = escape(text)

        # Build a:rPr attributes and children
        attrs = []
        if bold:
            attrs.append('b="1"')
        if italic:
            attrs.append('i="1"')
        if underline:
            attrs.append('u="%s"' % self._map_underline(underline if isinstance(underline, str) else "single"))
        if strike:
            attrs.append('strike="sngStrike"')
        if size is not None:
            try:
                sz_val = int(size)
                if sz_val < 1000:
                    sz_val = sz_val * 100
            except Exception:
                sz_val = None
            if sz_val:
                attrs.append('sz="%s"' % sz_val)
        if lang:
            attrs.append('lang="%s"' % lang)
        if rtl:
            attrs.append('rtl="1"')
        if subscript:
            attrs.append('baseline="-25000"')
        if superscript:
            attrs.append('baseline="30000"')

        rpr_children = ""
        if font:
            rpr_children += '<a:latin typeface="{font}"/><a:cs typeface="{font}"/><a:ea typeface="{font}"/>'.format(
                font=font
            )
        if color:
            if color[0] == "#":
                color = color[1:]
            rpr_children += '<a:solidFill><a:srgbClr val="%s"/></a:solidFill>' % color
        if url_id:
            rpr_children += '<a:hlinkClick r:id="%s"/>' % url_id

        rpr = ""
        if attrs or rpr_children:
            rpr = "<a:rPr {attrs}>{children}</a:rPr>".format(
                attrs=(" ".join(attrs)) if attrs else "",
                children=rpr_children,
            )

        xml = "<a:r>" + rpr + "<a:t>%s</a:t></a:r>" % text
        # Wrap in hyperlink at run-level is not needed; we embed a:hlinkClick in rPr
        self.xml += xml

    def __unicode__(self):
        return self.xml

    def __str__(self):
        return self.xml

    def __html__(self):
        return self.xml


class RichTextParagraph(object):
    """Generate PPTX paragraph(s) containing given rich text."""

    def __init__(self, text=None, **text_prop):
        self.xml = ""
        if text is not None:
            self.add(text, **text_prop)

    def add(self, text, parastyle=None):  # parastyle ignored for PPTX
        if not isinstance(text, RichText):
            text = RichText(text)

        prop = ""
        # parastyle mapping not implemented in PPTX XML output
        xml = "<a:p>"
        if prop:
            xml += "<a:pPr>%s</a:pPr>" % prop
        xml += text.xml
        xml += "</a:p>"
        self.xml += xml

    def __unicode__(self):
        return self.xml

    def __str__(self):
        return self.xml

    def __html__(self):
        return self.xml


R = RichText
RP = RichTextParagraph
