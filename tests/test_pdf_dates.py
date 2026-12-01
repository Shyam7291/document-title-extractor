"""Offline regression tests. Run with python -m unittest -v."""
import io
import re
import tempfile
import unittest
from collections import Counter
from pathlib import Path
from unittest.mock import patch

from pdfminer.pdftypes import PDFStream
from pdfminer.psparser import LIT

import httpx
from openpyxl import Workbook, load_workbook
from pypdf import PdfWriter
from pypdf.generic import DecodedStreamObject, NameObject

import pdf_dates as app

CREATED = "D:20240130235000-05'00'"
MODIFIED = "D:20240201073000+05'30'"
XML = '''<x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF
 xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#"
 xmlns:a="http://ns.adobe.com/xap/1.0/"><rdf:Description rdf:about=""
 a:CreateDate="2024-01-31T04:50:00Z"><a:ModifyDate>2024-02-01T07:30:00+05:30</a:ModifyDate>
 </rdf:Description></rdf:RDF></x:xmpmeta>'''.encode()


def pdf(info=None, xml=None, password=None, padding=100_000):
    w = PdfWriter()
    w.add_blank_page(width=40, height=50)
    if info:
        w.add_metadata(info)
    if padding:
        # A long page stream makes metadata-only byte savings measurable.
        obj = DecodedStreamObject()
        obj.set_data(b' ' * padding)
        w.pages[0][NameObject('/Contents')] = w._add_object(obj)
    if xml is not None:
        obj = DecodedStreamObject()
        obj.set_data(xml)
        obj = obj.flate_encode()
        obj[NameObject('/Type')] = NameObject('/Metadata')
        obj[NameObject('/Subtype')] = NameObject('/XML')
        w.root_object[NameObject('/Metadata')] = w._add_object(obj)
    if password is not None:
        w.encrypt(password, algorithm='AES-256')
    f = io.BytesIO()
    w.write(f)
    return f.getvalue()


class BytesBody(httpx.SyncByteStream):
    def __init__(self, data):
        self.data = data

    def __iter__(self):
        yield self.data


class Origin:
    def __init__(self, data, mode='range'):
        self.data, self.mode = data, mode
        self.calls = Counter()

    def __call__(self, request):
        self.calls[request.url.path] += 1
        n = self.calls[request.url.path]
        headers = {'ETag': '"one"', 'Last-Modified': 'Tue, 01 Dec 2020 11:00:00 GMT'}
        data = self.data
        status = 200
        if self.mode == 'redirect' and request.url.path == '/a':
            return httpx.Response(302, headers={'Location': '/target'})
        if self.mode == 'retry' and n == 1:
            return httpx.Response(429, headers={'Retry-After': '0'})
        if self.mode == 'forbidden':
            return httpx.Response(403)
        if self.mode == 'change' and n > 1:
            headers['ETag'] = '"two"'
        if self.mode != 'full' and (ranges := request.headers.get('Range')):
            start, end = map(int, re.fullmatch(r'bytes=(\d+)-(\d+)', ranges).groups())
            end = min(end, len(data) - 1)
            status = 206
            headers['Content-Range'] = f'bytes {start}-{end}/{len(data)}'
            if self.mode == 'bad_range':
                headers['Content-Range'] = 'bytes 10-20/999'
            data = data[start:end+1]
        headers['Content-Length'] = str(len(data))
        return httpx.Response(status, headers=headers, stream=BytesBody(data))


def read(data, mode='range', **kwargs):
    origin = Origin(data, mode)
    with httpx.Client(transport=httpx.MockTransport(origin), follow_redirects=True) as client:
        return app.extract(client, 'https://example.test/a', **kwargs)


class Extraction(unittest.TestCase):
    def test_sparse_both_sources_same_instant(self):
        data = pdf({'/CreationDate': CREATED, '/ModDate': MODIFIED}, XML)
        r = read(data)
        self.assertEqual((r['pdf_status'], r['pdf_review']), ('ok', ''), r)
        self.assertLess(r['pdf_bytes_read'], len(data) // 2)
        self.assertEqual(r['pdf_created'], '2024-01-30T23:50:00-05:00')
        self.assertEqual(r['modified_source'], 'info')

    def test_xmp_only_and_invalid_info(self):
        r = read(pdf({'/CreationDate': 'D:202413'}, XML))
        self.assertEqual(r['created_source'], 'xmp')
        self.assertEqual(r['modified_source'], 'xmp')
        self.assertIn('info created invalid', r['pdf_review'])
        self.assertEqual(r['info_created_raw'], 'D:202413')

    def test_conflict_and_incomplete_precision(self):
        r = read(pdf({'/CreationDate': 'D:2023'}, XML))
        self.assertEqual(r['pdf_created'], '2023')
        self.assertIn('created values differ', r['pdf_review'])

    def test_do_not_use_http_or_metadata_edit_date(self):
        r = read(pdf(xml=XML.replace(b'CreateDate', b'MetadataDate').replace(b'ModifyDate', b'Other')))
        self.assertEqual((r['pdf_status'], r['pdf_modified']), ('no_dates', ''), r)

    def test_partial_and_invalid(self):
        self.assertEqual(read(pdf({'/ModDate': MODIFIED}))['pdf_status'], 'partial')
        self.assertEqual(read(pdf({'/ModDate': '03/04/2025'}))['pdf_status'], 'invalid_or_ambiguous_dates')

    def test_damaged_xmp_preserves_info(self):
        r = read(pdf({'/ModDate': MODIFIED}, b'<broken'))
        self.assertEqual(r['pdf_status'], 'partial')
        self.assertIn('incomplete', r['pdf_review'])

    def test_wrong_headers_retry_and_redirect(self):
        data = pdf(xml=XML)
        for mode in ('retry', 'redirect'):
            self.assertEqual(read(data, mode)['pdf_status'], 'ok')
        self.assertEqual(read(data, 'bad_range')['pdf_status'], 'full_read_required')
        self.assertEqual(read(data, 'bad_range', allow_full=True)['pdf_status'], 'ok')
        self.assertEqual(read(data, 'forbidden')['pdf_status'], 'access_denied')
        denied = read(data, 'forbidden', allow_full=True)
        self.assertEqual((denied['pdf_status'], denied['pdf_requests']), ('access_denied', 2))
        self.assertEqual(read(b'<html>sign in</html>', allow_full=True)['pdf_status'], 'not_pdf')

    def test_ignore_range_and_limits(self):
        data = pdf(xml=XML)
        r = read(data, 'full')
        self.assertEqual((r['pdf_status'], r['pdf_bytes_read']), ('full_read_required', 0))
        r = read(data, 'full', allow_full=True)
        self.assertEqual((r['pdf_status'], r['pdf_transfer'], r['pdf_requests']), ('ok', 'full_in_memory', 1))
        self.assertEqual(read(data, 'full', allow_full=True, full_cap=1024)['pdf_status'], 'size_limit')

    def test_small_file_and_protected_file(self):
        tiny = pdf({'/CreationDate': CREATED, '/ModDate': MODIFIED}, padding=0)
        r = read(tiny)
        self.assertLess(r['pdf_bytes_read'], len(tiny))
        self.assertEqual(read(tiny, allow_full=True)['pdf_status'], 'ok')
        protected = pdf({'/ModDate': MODIFIED}, password='secret')
        self.assertEqual(read(protected)['pdf_status'], 'password_required')
        self.assertEqual(read(protected, password='secret')['pdf_status'], 'partial')

    def test_change_restarts_from_single_snapshot(self):
        data = pdf(xml=XML)
        strict = read(data, 'change')
        self.assertEqual((strict['pdf_status'], strict['pdf_created']), ('resource_changed', ''))
        recovered = read(data, 'change', allow_full=True)
        self.assertEqual((recovered['pdf_status'], recovered['pdf_transfer']), ('ok', 'full_in_memory'))

    def test_latest_incremental_revision(self):
        prev = pdf({'/CreationDate': CREATED, '/ModDate': 'D:19990101'})
        w = PdfWriter(io.BytesIO(prev), incremental=True)
        w.add_metadata({'/ModDate': MODIFIED})
        f = io.BytesIO()
        w.write(f)
        r = read(f.getvalue())
        self.assertEqual(r['info_modified_raw'], MODIFIED, r)

    def test_recover_broken_xref_with_second_reader(self):
        data = pdf({'/CreationDate': CREATED, '/ModDate': MODIFIED}, XML)
        damaged = re.sub(rb'startxref\s+[0-9]+', b'startxref\n0', data)
        strict = read(damaged)
        self.assertLess(strict['pdf_bytes_read'], len(damaged))
        repaired = read(damaged, allow_full=True)
        self.assertIn('pdfminer', repaired['pdf_parser'])
        self.assertEqual(repaired['info_modified_raw'], MODIFIED)

    def test_false_dates_in_page_stream_are_ignored(self):
        data = pdf()
        decoy = b'/CreationDate (D:19990101000000Z) /ModDate (D:19990102000000Z)'
        data = data.replace(b' ' * len(decoy), decoy, 1)
        self.assertEqual(read(data)['pdf_status'], 'no_dates')

    def test_equivalent_offsets_at_minute_precision(self):
        self.assertEqual(app.equivalence('2024-01-01T00:15+05:30'),
                         app.equivalence('2023-12-31T18:45Z'))
        self.assertNotEqual(app.equivalence('2024-01-01T00:15Z'),
                            app.equivalence('2024-01-01T00:15:00Z'))

    def test_precision_only_recorded_separately(self):
        # Across midnight, the two stamps share a minute but only Info reports seconds.
        xml = XML.replace(b'2024-01-31T04:50:00Z', b'2024-01-31T04:50Z')
        row = read(pdf({'/CreationDate': CREATED.replace('235000', '235037')}, xml))
        self.assertEqual(row['pdf_created'], '2024-01-30T23:50:37-05:00')
        self.assertEqual(row['pdf_review'], '')
        self.assertEqual(row['pdf_precision_note'], 'created agrees to the minute (XMP omits seconds)')
        self.assertEqual(row['xmp_created_raw'], '2024-01-31T04:50Z')
        for different in [b'2024-01-31T04:51Z', b'2024-01-31T04:50', b'2024-01-31T04:50:01Z']:
            row = read(pdf({'/CreationDate': CREATED}, XML.replace(b'2024-01-31T04:50:00Z', different)))
            self.assertIn('created values differ', row['pdf_review'])
            self.assertEqual(row['pdf_precision_note'], '')

    def test_distinct_values_in_one_store_still_need_review(self):
        xml = XML.replace(b'</rdf:Description>', b'<a:CreateDate>2024-01-31T04:50Z</a:CreateDate></rdf:Description>')
        row = read(pdf({'/CreationDate': CREATED}, xml))
        self.assertIn('created values differ', row['pdf_review'])
        self.assertEqual(row['pdf_precision_note'], '')

    def test_identity_only_metadata_stream(self):
        for params in ({}, {'DecodeParms': {'Name': LIT('Identity')}},
                       {'DecodeParms': [None]}, {'DecodeParms': [{'Name': LIT('Identity')}]}):
            stream = PDFStream({'Filter': [LIT('Crypt')], **params}, XML)
            self.assertEqual(app.xmp_values(app.miner_xmp_data(stream))['created'],
                             ['2024-01-31T04:50:00Z'])
        # Keep ordinary and compound stream decoding in the library.
        for attrs in ({'Filter': LIT('Crypt'), 'DecodeParms': {'Name': LIT('StdCF')}},
                      {'Filter': [LIT('Crypt'), LIT('FlateDecode')]}):
            stream = PDFStream(attrs, b'encoded')
            with patch.object(stream, 'get_data', return_value=XML) as decoder:
                self.assertEqual(app.miner_xmp_data(stream), XML)
                decoder.assert_called_once()

    def test_large_non_pdf_stops_early(self):
        data = b'<html>Login required</html>' * 16000
        row = read(data, 'full', allow_full=True)
        self.assertEqual(row['pdf_status'], 'not_pdf')
        self.assertLessEqual(row['pdf_bytes_read'], 32 * 1024)
        self.assertLess(row['pdf_bytes_read'], len(data))

    def test_date_variants(self):
        expected = {'D:2024': '2024', 'D:20240229': '2024-02-29', 'D:20230229': '',
                    'D:202402290130': '2024-02-29T01:30', 'D:20241231235959Z00\'00\'': '2024-12-31T23:59:59Z',
                    '2024-02-29T22:01:55.123456789-0330': '2024-02-29T22:01:55.123456789-03:30',
                    '2024-03-04T10:29:24+18:61': '', '00/12/2003': ''}
        for raw, result in expected.items():
            self.assertEqual(app.normalized(raw), result, raw)

    def test_nested_or_conflicting_xmp(self):
        packet = XML.replace(b'</rdf:Description>', b'<a:History><rdf:Description a:CreateDate="1999"/></a:History></rdf:Description>')
        self.assertEqual(read(pdf(xml=packet))['pdf_created'], '2024-01-31T04:50:00Z')
        packet = XML.replace(b'</rdf:Description>', b'<a:CreateDate>1999</a:CreateDate></rdf:Description>')
        r = read(pdf(xml=packet))
        self.assertEqual((r['pdf_status'], r['pdf_created']), ('partial', ''))

    def test_excel_links_and_safe_text_output(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory)
            wb = Workbook()
            ws = wb.active
            ws.append(['Company', 'PDF Link'])
            ws.append(['Company A', 'Open PDF'])
            ws['B2'].hyperlink = 'https://example.test/a'
            ws['A2'].hyperlink = 'https://example.test/company'
            ws.append(['=1+2', '=HYPERLINK("https://example.test/a","Open")'])
            wb.save(path/'links.xlsx')
            headers, rows, i = app.read_table(path/'links.xlsx', None)
            self.assertEqual([r[i] for r in rows], ['https://example.test/a'] * 2)
            self.assertEqual(rows[0][0], 'Company A')
            app.save_results(path/'out.xlsx', headers, rows, ['', ''], {})
            report = load_workbook(path/'out.xlsx')
            self.assertEqual(report.active['A3'].data_type, 's')
            report.close()


if __name__ == '__main__':
    unittest.main()
