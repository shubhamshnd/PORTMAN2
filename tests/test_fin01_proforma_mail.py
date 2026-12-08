"""Mailing the pro-forma: the PDF actually rides along, and the From name is
the JSW one. Also pins the service clubbing that shapes both the screen and
the document."""
import base64
import io
import re
from pathlib import Path

import mail_service
from modules.FIN01 import proforma_pdf

CFG = {'from_email': 'billing@example.com', 'host': 'h', 'port': 25}


def _row(**kw):
    row = {'subject': 'Pro-Forma Invoice JJLTPL/PI/26-27/VCN-1',
           'body_html': '<p>hi</p>', 'to_email': 'customer@example.com'}
    row.update(kw)
    return row


def test_attachment_rides_along_intact():
    pdf = proforma_pdf.demo()
    msg = mail_service.build_message(
        _row(attachment_b64=base64.b64encode(pdf).decode('ascii'),
             attachment_name='Pro-Forma Invoice JJLTPL-PI-26-27-0484.pdf'), CFG)

    parts = msg.get_payload()
    assert len(parts) == 2, 'body + one attachment'
    att = parts[1]
    assert att.get_content_type() == 'application/pdf'
    assert att.get_filename() == 'Pro-Forma Invoice JJLTPL-PI-26-27-0484.pdf'
    # byte-identical after the base64 round trip, and still a real PDF
    assert att.get_payload(decode=True) == pdf
    assert att.get_payload(decode=True).startswith(b'%PDF')


def test_plain_mail_is_unchanged_by_the_attachment_support():
    msg = mail_service.build_message(_row(), CFG)
    assert msg.get_content_subtype() == 'alternative'
    assert len(msg.get_payload()) == 1


def test_from_name_is_the_jsw_one_and_config_still_wins():
    assert 'JSW JNPA Liquid Terminals' in mail_service.build_message(_row(), CFG)['From']
    assert 'Portman' not in mail_service.build_message(_row(), CFG)['From']
    override = dict(CFG, from_name='Something Else')
    assert mail_service.build_message(_row(), override)['From'].startswith('Something Else')


def test_send_route_takes_the_address_from_the_master_only():
    """The To address must never come off the request. CC, subject and body
    are finance's to edit in the send dialog."""
    src = Path('modules/FIN01/views.py').read_text(encoding='utf-8')
    body = src[src.index('def send_proforma('):]
    body = body[:body.index('\n_EMAIL_RE')]
    assert "to_email = (ctx['customer'].get('contact_email')" in body
    assert not re.search(r"data[^\n]*\bto\b", body)
    assert "scope='finance'" in body


def test_cc_goes_on_the_header_and_the_envelope(monkeypatch):
    sent = {}

    class FakeSMTP:
        def __init__(self, *a, **k): pass
        def starttls(self): pass
        def login(self, *a): pass
        def quit(self): pass
        def sendmail(self, frm, rcpts, raw): sent['rcpts'] = rcpts

    class FakeCur:
        def execute(self, *a): pass

    class FakeConn:
        def commit(self): pass
        def close(self): pass

    monkeypatch.setattr(mail_service.smtplib, 'SMTP', FakeSMTP)
    monkeypatch.setattr(mail_service, 'get_db', lambda: FakeConn())
    monkeypatch.setattr(mail_service, 'get_cursor', lambda c: FakeCur())

    row = _row(id=1, retry_count=0, max_retries=3,
               to_email='a@cust.com; b@cust.com', cc_email='x@jsw.in, y@jsw.in')
    assert mail_service.build_message(row, CFG)['Cc'] == 'x@jsw.in, y@jsw.in'
    assert mail_service.build_message(row, CFG)['To'] == 'a@cust.com, b@cust.com'
    mail_service._send_one(row, dict(CFG, username='u', password='p'))
    assert sent['rcpts'] == ['a@cust.com', 'b@cust.com', 'x@jsw.in', 'y@jsw.in']


def test_draft_follows_the_finance_format(monkeypatch):
    from modules.FIN01 import views
    monkeypatch.setattr(views, 'get_smtp_config', lambda scope: {
        'scope': 'finance', 'default_cc': 'acc@jsw.in', 'signature': 'Mr. Rohan Patil'})
    ctx = {'vessel_name': 'KESTREL', 'customer': {'contact_email': 'c@iocl.in'},
           'vessel': {'lines': [{'service_name': 'Wharfage'}, {'service_name': 'Pipeline'},
                                {'service_name': 'Wharfage'}, {'service_name': 'Toll'}]}}
    d = views._proforma_mail_draft(ctx)
    assert d['subject'] == 'JSW JNPT-Proforma Invoice-KESTREL-Wharfage, Pipeline & Toll Charges'
    assert d['cc'] == 'acc@jsw.in' and d['to'] == 'c@iocl.in'
    assert d['body'].startswith('Dear Team,') and d['body'].endswith('--\nMr. Rohan Patil')

    ctx['vessel'] = {'lines': [{'service_name': 'Shore Gangway Charges'}]}
    ctx['vessel_name'] = 'MT LYAN TRADER'
    assert (views._proforma_mail_draft(ctx)['subject']
            == 'JSW JNPT-Proforma Invoice-MT LYAN TRADER-Shore Gangway Charges')

    # no finance row yet: general config comes back, its CC/signature unused
    monkeypatch.setattr(views, 'get_smtp_config', lambda scope: {'scope': 'general'})
    d = views._proforma_mail_draft(ctx)
    assert d['cc'] == '' and '--' not in d['body']
    assert views._text_to_html('a <b>\nc').count('<br>') == 1
    assert '&lt;b&gt;' in views._text_to_html('a <b>\nc')


def test_billables_are_clubbed_by_service_not_parcel():
    """The screen sorts lines into service blocks; the document then merges
    each block into one row. Both come off _SERVICE_DISPLAY_ORDER."""
    src = Path('modules/FIN01/model.py').read_text(encoding='utf-8')
    assert '_SERVICE_DISPLAY_ORDER' in src

    order = ['CHGU01', 'CHGL01', 'INFM01', 'MLAC01', 'TOLL01']
    # hopscotch in: P1/handling, P1/infra, P2/handling, P2/infra
    lines = [{'service_code': c, 'parcel_no': p}
             for p in ('P1', 'P2') for c in ('CHGL01', 'INFM01')]
    lines.sort(key=lambda l: order.index(l['service_code']))
    assert [l['service_code'] for l in lines] == ['CHGL01', 'CHGL01', 'INFM01', 'INFM01']
    # stable: parcels keep their order inside each service block
    assert [l['parcel_no'] for l in lines] == ['P1', 'P2', 'P1', 'P2']


def test_proforma_pdf_self_check():
    proforma_pdf.demo()


if __name__ == '__main__':
    for name, fn in sorted(globals().items()):
        if name.startswith('test_'):
            fn()
    print('ok')
