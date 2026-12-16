"""XML backend for byte-faithful platform dumps."""
from lxml import etree


def parse_xml(data):
    parser = etree.XMLParser(resolve_entities=False, no_network=True, remove_comments=True, remove_pis=True)
    root = etree.fromstring(data, parser)
    if root.getroottree().docinfo.doctype:
        raise ValueError("DTD declarations are not supported in spreadsheet XML")
    return root


def raw_xml(el):
    return etree.tostring(el, encoding="unicode", with_tail=False)
