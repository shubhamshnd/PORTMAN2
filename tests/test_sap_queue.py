"""SAP outbound queue state machine, synced with the parent PORTMAN app.

SAP's HTTP call is stubbed, so no real SAP is touched. Checks:
  - only the "Invoice saved in staging table" ack counts as success
  - a failed attempt bumps retry_count and stays 'pending' with no cap
  - a failed manual send re-arms the retry loop; a later success marks it 'sent'
  - a post that SAP already booked (callback stamped a doc no.) is not re-posted
"""
import json

import sap_client
import sap_queue
from database import get_db, get_cursor


def _row(qid):
    conn = get_db(); cur = get_cursor(conn)
    cur.execute('SELECT * FROM sap_outbound_queue WHERE id=%s', [qid])
    r = cur.fetchone(); conn.close()
    return dict(r)


def _exec(sql, params):
    conn = get_db(); cur = get_cursor(conn)
    cur.execute(sql, params)
    conn.commit(); conn.close()


def test_only_staging_ack_is_success(monkeypatch):
    class Resp:
        def __init__(self, text):
            self.text, self.ok, self.status_code = text, True, 200

        def json(self):
            return json.loads(self.text)

    monkeypatch.setattr(sap_client, 'get_active_config', lambda: {'base_url': 'http://x'})
    monkeypatch.setattr(sap_client, '_get_oauth_token', lambda cfg: 'T')
    monkeypatch.setattr(sap_client, '_write_log', lambda *a, **k: 0)
    for text, ok in [
        ('{"Record":[{"Invoice":"A","Status":"N","Message":"Invoice saved in staging table"}]}', True),
        ('-', False),
        ('{"Record":[{"Invoice":"A","Status":"E","Message":"-"}]}', False),
    ]:
        monkeypatch.setattr(sap_client.requests, 'post', lambda *a, _t=text, **k: Resp(_t))
        res = sap_client.post_invoice_to_sap({}, 'Invoice', 0, 'A')
        assert res['ok'] is ok, (text, res)


def test_retry_forever_then_manual_send(monkeypatch):
    monkeypatch.setattr(sap_queue, 'trigger', lambda: None)
    outcome = {'ok': False}
    monkeypatch.setattr(sap_client, 'post_invoice_to_sap', lambda *a, **k: {
        'ok': outcome['ok'], 'sap_document_number': 'DOC1' if outcome['ok'] else None,
        'message': 'stub fail', 'log_id': 0})
    # job_type 'test' has no side effects; invoice_id=None skips the dedupe index.
    qid = sap_queue.enqueue('test', 'Test', 0, 'SELFCHECK', {'x': 1}, invoice_id=None)
    try:
        for expected in range(1, sap_queue.MAX_RETRIES + 3):  # past the old 10-try cap
            _exec('UPDATE sap_outbound_queue SET next_attempt_at=NULL WHERE id=%s', [qid])
            sap_queue.process_sap_queue()
            r = _row(qid)
            assert (r['retry_count'], r['status'], r['last_error']) == (expected, 'pending', 'stub fail')

        res = sap_queue.manual_send(qid)
        assert not res['ok'] and _row(qid)['status'] == 'pending', res

        outcome['ok'] = True
        assert sap_queue.manual_send(qid)['ok']
        r = _row(qid)
        assert (r['status'], r['sap_document_number']) == ('sent', 'DOC1')
    finally:
        _exec('DELETE FROM sap_outbound_queue WHERE id=%s', [qid])


def test_already_in_sap_is_not_reposted(monkeypatch):
    monkeypatch.setattr(sap_queue, 'trigger', lambda: None)
    calls = []
    monkeypatch.setattr(sap_client, 'post_invoice_to_sap', lambda *a, **k: calls.append(1) or {'ok': True})
    monkeypatch.setattr(sap_queue, '_already_in_sap', lambda row: 'CALLBACKDOC')
    qid = sap_queue.enqueue('post', 'Invoice', 0, 'SELFCHECK2', {'x': 1}, invoice_id=None)
    try:
        sap_queue.process_sap_queue()
        r = _row(qid)
        assert not calls, 'reposted an invoice already in SAP'
        assert (r['status'], r['sap_document_number']) == ('sent', 'CALLBACKDOC')
    finally:
        _exec('DELETE FROM sap_outbound_queue WHERE id=%s', [qid])
