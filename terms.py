import sys
import xml.etree.ElementTree as ET

try:
    from win32com.client import Dispatch, constants  # poetry install pywin32 (32-bit)
except ImportError:
    print("Please 'poetry add pywin32' (use 32-bit Python for QB Desktop).")
    sys.exit(1)


def build_terms_query() -> str:
    """Return a minimal TermsQueryRq XML."""
    # Use a conservative qbXML version that works broadly with QB Desktop.
    # The processing-instruction <?qbxml ...?> is expected by QB.
    qbxml = (
        '<?xml version="1.0" encoding="utf-8"?>\n'
        '<?qbxml version="13.0"?>\n'
        "<QBXML>"
        '<QBXMLMsgsRq onError="stopOnError">'
        '<TermsQueryRq requestID="1"></TermsQueryRq>'
        "</QBXMLMsgsRq>"
        "</QBXML>"
    )
    return qbxml


def _text_or_none(elem: ET.Element | None, tag: str) -> str | None:
    if elem is None:
        return None
    child = elem.find(tag)
    return child.text.strip() if child is not None and child.text is not None else None


def parse_and_print(response_xml: str) -> None:
    """Parse response and print term name + discount days."""
    # Some QBXML responses can contain leading BOM or whitespace; strip it.
    xml_str = response_xml.lstrip("\ufeff").strip()

    # Parse XML
    root = ET.fromstring(xml_str)

    # Collect both StandardTermsRet and DateDrivenTermsRet
    # Example structures:
    # <StandardTermsRet>
    #   <Name>Net 30</Name>
    #   <StdDueDays>30</StdDueDays>
    #   <StdDiscountDays>10</StdDiscountDays>
    #   <DiscountPct>2.0</DiscountPct>
    # </StandardTermsRet>
    #
    # <DateDrivenTermsRet>
    #   <Name>Due on 15th</Name>
    #   <DayOfMonthDue>15</DayOfMonthDue>
    #   <DiscountDayOfMonth>10</DiscountDayOfMonth>
    #   <DiscountPct>2.0</DiscountPct>
    # </DateDrivenTermsRet>

    # Standard terms
    for term in root.findall(".//StandardTermsRet"):
        name = _text_or_none(term, "Name") or "(Unnamed Standard Terms)"
        # For "discount days" the relevant QBXML field is StdDiscountDays
        disc_days = _text_or_none(term, "StdDiscountDays")
        if disc_days:
            print(f"{name} — discount days: {disc_days}")
        else:
            print(f"{name} — discount days: (none)")

    # Date-driven terms
    for term in root.findall(".//DateDrivenTermsRet"):
        name = _text_or_none(term, "Name") or "(Unnamed Date-Driven Terms)"
        # In date-driven, the closest concept is DiscountDayOfMonth
        disc_dom = _text_or_none(term, "DiscountDayOfMonth")
        if disc_dom:
            print(f"{name} — discount day of month: {disc_dom}")
        else:
            # Fall back to saying none if no discount day is configured
            print(f"{name} — discount day of month: (none)")


def main():
    # Fallbacks if pywin32 doesn't expose these constants on your machine
    ct_local_qbd = getattr(constants, "ctLocalQBD", 1)  # 1 = local QBD
    om_dont_care = getattr(constants, "omDontCare", 0)  # 0 = DoNotCare

    rp = None
    ticket = None
    try:
        rp = Dispatch("QBXMLRP2.RequestProcessor")
        rp.OpenConnection2("", "Python QBXML Demo", ct_local_qbd)
        ticket = rp.BeginSession("", om_dont_care)

        request_xml = build_terms_query()
        response_xml = rp.ProcessRequest(ticket, request_xml)
        with open("response.xml", "w", encoding="utf-8") as file:
            file.write(response_xml)
        parse_and_print(response_xml)

    finally:
        if rp and ticket:
            try:
                rp.EndSession(ticket)
            except Exception:
                pass
        if rp:
            try:
                rp.CloseConnection()
            except Exception:
                pass


if __name__ == "__main__":
    main()
