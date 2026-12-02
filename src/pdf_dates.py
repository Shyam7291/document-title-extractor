#!/usr/bin/env python3
"""Read embedded PDF Properties dates from HTTP(S) links into an Excel workbook."""
from __future__ import annotations

import argparse
import csv
import io
import json
import logging
import os
import random
import re
import ssl
import sys
import tempfile
import time
from collections import Counter, defaultdict, deque
from concurrent.futures import FIRST_COMPLETED, ThreadPoolExecutor, wait
from dataclasses import dataclass, field
from datetime import datetime, timezone
from email.utils import parsedate_to_datetime
from pathlib import Path
from urllib.parse import urldefrag, urlsplit
from xml.etree import ElementTree as ET

import httpx
from openpyxl import Workbook, load_workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from pdfminer.pdfdocument import PDFDocument, PDFPasswordIncorrect
from pdfminer.pdfparser import PDFParser
from pdfminer.pdftypes import PDFStream, resolve1
from pdfminer.psparser import LIT
from pdfminer.utils import decode_text
from pypdf import PdfReader
from pypdf.errors import FileNotDecryptedError, WrongPasswordError

MIB = 1024 ** 2
PREFIX = 64
HEADER_WINDOW = 1024
RANGE_LIMIT = 4 * MIB
REQUEST_LIMIT = 64
MAX_XML = 2 * MIB
FIELDS = ('created', 'modified')
COLUMNS = ('pdf_created', 'pdf_modified', 'pdf_status', 'pdf_review',
           'created_source', 'modified_source', 'info_created_raw', 'info_modified_raw',
           'xmp_created_raw', 'xmp_modified_raw', 'pdf_parser', 'pdf_transfer',
           'pdf_bytes_read', 'pdf_file_bytes', 'pdf_requests', 'pdf_detail', 'pdf_precision_note',
           'pdf_date_source', 'pdf_dates_verified_utc')


class Problem(Exception):
    def __init__(self, code, detail):
        super().__init__(detail)
        self.code = code


class NeedFull(Problem):
    def __init__(self, detail):
        super().__init__('full_read_required', detail)


class Changed(Problem):
    def __init__(self):
        super().__init__('resource_changed', 'The representation changed during range reads.')


class Retry(Exception):
    pass


def retry_delay(value, attempt):
    if value:
        try:
            return max(0, float(value))
        except ValueError:
            try:
                return max(0, parsedate_to_datetime(value).timestamp() - time.time())
            except (ValueError, TypeError, OverflowError):
                pass
    return (2 ** attempt) * 0.4 + random.uniform(0, 0.2)


class Remote:
    """Fetch bounded ranges and validate offsets, total length and origin validators."""
    def __init__(self, client, url, allow_full, full_cap):
        self.client, self.url = client, url
        self.allow_full, self.full_cap = allow_full, full_cap
        self.size = None
        self.identity = None
        self.calls = self.bytes_read = 0
        self.transfer = 'none'
        self.changed = False
        self.deadline = time.monotonic() + 120

    def _body(self, response, cap, decoded=False):
        data = bytearray()
        header_checked = not decoded
        iterator = response.iter_bytes if decoded else response.iter_raw
        for chunk in iterator(chunk_size=min(32 * 1024, cap + 1)):
            self.bytes_read += len(chunk)
            if time.monotonic() >= self.deadline:
                raise Problem('timeout', 'Per-link network time budget reached.')
            if len(data) + len(chunk) > cap:
                raise Problem('size_limit', 'Response exceeded the configured byte limit.')
            data.extend(chunk)
            if not header_checked and len(data) >= HEADER_WINDOW:
                check_header(data)
                header_checked = True
        return bytes(data)

    def fetch(self, start=None, end=None):
        ranged = start is not None
        headers = {'Accept-Encoding': 'identity'}
        if ranged:
            headers['Range'] = f'bytes={start}-{end}'
            if self.identity:
                _, etag, modified = self.identity
                if etag and not etag.startswith('W/'):
                    headers['If-Match'] = etag
                elif modified:
                    headers['If-Unmodified-Since'] = modified
        for attempt in range(3):
            remaining = self.deadline - time.monotonic()
            if remaining <= 0:
                raise Problem('timeout', 'Per-link network time budget reached.')
            if ranged and self.calls >= REQUEST_LIMIT:
                raise NeedFull('Sparse read reached its request budget.')
            self.calls += 1
            try:
                with self.client.stream('GET', self.url, headers=headers,
                                        timeout=min(15.0, remaining)) as r:
                    if r.status_code in {408, 429, 500, 502, 503, 504}:
                        delay = retry_delay(r.headers.get('Retry-After'), attempt)
                        if attempt == 2 or delay > min(30, remaining):
                            raise Problem('http_error', f'HTTP {r.status_code}; retry later.')
                        raise Retry(delay)
                    if r.status_code == 412:
                        self.changed = True
                        raise Changed()
                    if ranged and r.status_code == 403 and self.allow_full:
                        raise NeedFull('Server rejected the range request (HTTP 403).')
                    if r.status_code == 403:
                        raise Problem('access_denied', 'HTTP 403. The host refused this request.')
                    if ranged and r.status_code in {400, 405, 406, 416, 501}:
                        raise NeedFull(f'Server rejected the byte range (HTTP {r.status_code}).')
                    if r.status_code not in {200, 206}:
                        raise Problem('http_error', f'HTTP {r.status_code}.')
                    identity = (str(r.url), r.headers.get('etag'), r.headers.get('last-modified'))
                    if ranged and self.identity and identity != self.identity:
                        self.changed = True
                        raise Changed()
                    if r.status_code == 200:
                        if ranged and (start != 0 or not self.allow_full):
                            raise NeedFull('Server returned a complete response to a range request.')
                        if not self.allow_full:
                            raise NeedFull('A complete response is required.')
                        length = r.headers.get('content-length', '')
                        if length.isdigit() and int(length) > self.full_cap:
                            raise Problem('size_limit', 'Complete response exceeds --max-full-mib.')
                        self.transfer = 'full_in_memory'
                        body = self._body(r, self.full_cap, decoded=True)
                        self.size = len(body)
                        return body
                    if not ranged:
                        raise Problem('http_error', 'Unexpected partial response to a full request.')
                    m = re.fullmatch(r'bytes (\d+)-(\d+)/(\d+)', r.headers.get('content-range', ''), re.I)
                    if not m or r.headers.get('content-encoding', 'identity').lower() != 'identity':
                        raise NeedFull('Unusable Content-Range or encoded partial response.')
                    first, last, size = map(int, m.groups())
                    if self.size is not None and self.size != size:
                        self.changed = True
                        raise Changed()
                    if not size or first != start or last != min(end, size - 1) or last < first:
                        raise NeedFull('Server returned different byte offsets than requested.')
                    self.size, self.identity, self.url = size, identity, identity[0]
                    if first == 0 and last + 1 == size and not self.allow_full:
                        raise NeedFull('This first range would contain the entire PDF.')
                    declared = r.headers.get('content-length')
                    if declared is not None and (not declared.isdigit() or int(declared) != last - first + 1):
                        raise NeedFull('Content-Length does not match the requested range.')
                    try:
                        data = self._body(r, last - first + 1)
                    except Problem as exc:
                        if exc.code == 'size_limit':
                            raise NeedFull('Partial response exceeded its declared range.') from exc
                        raise
                    if len(data) != last - first + 1:
                        raise httpx.ReadError('Truncated partial response.')
                    self.transfer = 'byte_ranges'
                    return data
            except Retry as exc:
                time.sleep(exc.args[0])
            except httpx.TransportError as exc:
                if attempt == 2:
                    raise Problem('network_error', type(exc).__name__) from exc
                time.sleep(retry_delay(None, attempt))
            except httpx.HTTPError as exc:
                raise Problem('network_error', type(exc).__name__) from exc


class RangeFile(io.RawIOBase):
    """Seekable reader with non-overlapping cached blocks and a hard sparse-read budget."""
    def __init__(self, remote, prefix):
        super().__init__()
        self.remote, self.prefix = remote, prefix
        self.length = remote.size
        self.block = min(64 * 1024, max(32, self.length // 24))
        self.cache = {}
        self.cached = len(prefix)
        self.pos = 0

    def readable(self):
        return True

    def seekable(self):
        return True

    def tell(self):
        return self.pos

    def seek(self, offset, whence=0):
        base = (0, self.pos, self.length)[whence] if whence in (0, 1, 2) else None
        if base is None or base + offset < 0:
            raise ValueError('Invalid seek')
        self.pos = base + offset
        return self.pos

    def _block_at(self, pos):
        if pos < len(self.prefix):
            return self.prefix, pos
        index, offset = divmod(pos - len(self.prefix), self.block)
        if index not in self.cache:
            start = len(self.prefix) + index * self.block
            end = min(start + self.block, self.length) - 1
            after = self.cached + end - start + 1
            if after > RANGE_LIMIT or self.remote.calls >= REQUEST_LIMIT:
                raise NeedFull('Sparse read reached its byte or request budget.')
            if after == self.length and self.remote.allow_full and after > self.remote.full_cap:
                raise Problem('size_limit', 'Complete transfer exceeds --max-full-mib.')
            if after == self.length and not self.remote.allow_full:
                raise NeedFull('Reading another block would transfer the entire PDF.')
            self.cache[index] = self.remote.fetch(start, end)
            self.cached = after
            if self.cached == self.length:
                self.remote.transfer = 'complete_via_ranges'
        return self.cache[index], offset

    def read(self, size=-1):
        available = max(0, self.length - self.pos)
        count = available if size is None or size < 0 else min(size, available)
        if count > RANGE_LIMIT:
            raise NeedFull('Parser requested a large contiguous buffer.')
        if not self.remote.allow_full and count > self.block:
            # A parser may request its entire read-ahead window before inspecting it.
            # Reject that read before filling the cache so a finer-grained parser can try.
            first = max(0, (self.pos - len(self.prefix)) // self.block)
            last = (self.pos + count - 1 - len(self.prefix)) // self.block
            blocks = (self.length - len(self.prefix) + self.block - 1) // self.block
            if last - first + 1 + len(self.cache) >= blocks:
                if all(i in self.cache or first <= i <= last for i in range(blocks)):
                    raise NeedFull('Parser read-ahead would transfer the entire PDF.')
        pieces = []
        while count:
            block, offset = self._block_at(self.pos)
            n = min(len(block) - offset, count)
            pieces.append(block[offset:offset + n])
            count -= n
            self.pos += n
        return b''.join(pieces)

    def readline(self, size=-1):
        pieces = []
        while self.pos < self.length and size != 0:
            block, offset = self._block_at(self.pos)
            end = len(block) if size < 0 else min(len(block), offset + size)
            newline = block.find(b'\n', offset, end)
            stop = end if newline < 0 else newline + 1
            pieces.append(block[offset:stop])
            used = stop - offset
            self.pos += used
            if size > 0:
                size -= used
            if newline >= 0:
                break
        return b''.join(pieces)


PDF_DATE = re.compile(r"(?:D:)?(\d{4}(?:\d{2}){0,5})(Z(?:00'?00'?)?|[+-]\d{2}(?:[':]?\d{2}'?)?)?", re.I | re.ASCII)
ISO_DATE = re.compile(r"(\d{4})(?:-(\d{2})(?:-(\d{2})(?:[Tt ](\d{2})(?::(\d{2})(?::(\d{2})([.,]\d+)?)?)?(Z|[+-]\d{2}(?::?\d{2})?)?)?)?)?", re.I | re.ASCII)


def normalized(value):
    """Preserve recorded precision and time zone, including an omitted offset."""
    s = value.strip()
    pdf = PDF_DATE.fullmatch(s)
    fraction = ''
    if pdf:
        digits, zone = pdf.groups()
        parts = [digits[:4]] + [digits[i:i+2] for i in range(4, len(digits), 2)]
    else:
        iso = ISO_DATE.fullmatch(s)
        if not iso:
            return ''
        *parts, fraction, zone = iso.groups()
        parts = [p for p in parts if p is not None]
        fraction = (fraction or '').replace(',', '.')
    try:
        values = [int(p) for p in parts]
        defaults = [1, 1, 1, 0, 0, 0]
        datetime(*(values + defaults[len(values):]))
    except ValueError:
        return ''
    out = ''.join(sep + part for sep, part in zip(('', '-', '-', 'T', ':', ':'), parts))
    if zone:
        if zone.upper().startswith('Z'):
            zone = 'Z'
        else:
            digits = zone[1:].replace("'", '').replace(':', '')
            hh, mm = int(digits[:2]), int(digits[2:] or '0')
            if hh > 23 or mm > 59:
                return ''
            zone = f'{zone[0]}{hh:02}:{mm:02}'
    return out + fraction + (zone or '')


def equivalence(value):
    # Compare explicitly zoned timestamps as instants without losing subsecond digits.
    m = re.fullmatch(r'(\d{4}-\d\d-\d\dT\d\d(?::\d\d){0,2})(\.\d+)?(Z|[+-]\d\d:\d\d)?', value)
    if not m:
        return value
    clock, frac, zone = m.groups()
    precision = len(clock)
    if zone:
        try:
            clock = datetime.fromisoformat(clock + zone.replace('Z', '+00:00')).astimezone(timezone.utc).isoformat()
        except (OverflowError, ValueError):
            return value
    return (precision, clock, (frac or '').rstrip('0').rstrip('.'))


MINUTE_OR_SECOND = re.compile(
    r'(\d{4}-\d\d-\d\dT\d\d:\d\d)(:\d\d(?:\.\d+)?)?(Z|[+-]\d\d:\d\d)?'
)


def minute_precision_note(name, info, xmp):
    """Recognize a minute/second precision difference across two unambiguous stores."""
    left, right = MINUTE_OR_SECOND.fullmatch(info), MINUTE_OR_SECOND.fullmatch(xmp)
    if not left or not right or bool(left[2]) == bool(right[2]):
        return ''
    if bool(left[3]) != bool(right[3]):
        return ''  # An omitted offset cannot establish agreement with a zoned time.
    # Compare at the recorded minute, including date rollovers across UTC offsets.
    info_minute = datetime.fromisoformat(left[1] + (left[3] or ''))
    xmp_minute = datetime.fromisoformat(right[1] + (right[3] or ''))
    if info_minute != xmp_minute:
        return ''
    coarser = 'XMP' if left[2] else 'Info'
    return f'{name} agrees to the minute ({coarser} omits seconds)'


def miner_xmp_data(stream: PDFStream):
    """Read an explicitly cleartext metadata stream after the document was opened."""
    declared = resolve1(stream.get('Filter'))
    if isinstance(declared, list) and len(declared) == 1:
        declared = resolve1(declared[0])
    if declared == LIT('Crypt'):
        params = resolve1(stream.get('DecodeParms'))
        if isinstance(params, list) and len(params) == 1:
            params = resolve1(params[0])
        # ISO 32000-1 §7.4.10 defaults /Crypt to /Identity when /Name is absent.
        if params is None or (isinstance(params, dict) and
                              resolve1(params.get('Name', LIT('Identity'))) == LIT('Identity')):
            raw = stream.get_rawdata()
            if raw is not None:
                return raw
    return stream.get_data()


class PlainXML(ET.TreeBuilder):
    def doctype(self, name, pubid, system):
        raise ValueError('DTD in XMP packet')


def xmp_values(packet):
    if not packet or not packet.strip():
        return {}
    if len(packet) > MAX_XML:
        raise ValueError('XMP packet exceeds size limit')
    root = ET.fromstring(packet, parser=ET.XMLParser(target=PlainXML()))
    rdf = '{http://www.w3.org/1999/02/22-rdf-syntax-ns#}'
    xmp = '{http://ns.adobe.com/xap/1.0/}'
    graph = root if root.tag == rdf + 'RDF' else root.find(rdf + 'RDF')
    if graph is None:
        raise ValueError('Missing document RDF graph')
    descriptions = graph.findall(rdf + 'Description')
    subjects = {d.get(rdf + 'about', '') for d in descriptions}
    if len(subjects) > 1 and '' not in subjects:
        raise ValueError('Ambiguous XMP document subject')
    values = defaultdict(list)
    for d in descriptions:
        if '' in subjects and d.get(rdf + 'about', ''):
            continue
        for name, prop in zip(FIELDS, ('CreateDate', 'ModifyDate')):
            tag = xmp + prop
            candidates = [d.get(tag)]
            for element in d.findall(tag):
                qualified = element.find(rdf + 'value')
                if qualified is None:
                    qualified = element.find(f'{rdf}Description/{rdf}value')
                candidates.append(qualified.text if qualified is not None else element.text)
            for v in candidates:
                if v and v.strip() and v.strip() not in values[name]:
                    values[name].append(v.strip())
    return values


def as_text(value):
    if isinstance(value, bytes):
        if value.startswith((b'\xff\xfe', b'\xfe\xff')):
            return value.decode('utf-16', errors='replace')
        if value.startswith(b'\xef\xbb\xbf'):
            return value.decode('utf-8-sig', errors='replace')
        return decode_text(value)
    return value if isinstance(value, str) else ''


@dataclass
class Evidence:
    values: dict = field(default_factory=dict)
    parsers: list = field(default_factory=list)
    issues: list = field(default_factory=list)
    checked: set = field(default_factory=set)

    def issue(self, error, stage):
        if isinstance(error, (WrongPasswordError, FileNotDecryptedError, PDFPasswordIncorrect)):
            error = Problem('password_required', 'A valid PDF password is required.')
        elif not isinstance(error, Problem):
            error = Problem('parse_error', type(error).__name__)
        self.issues.append((error, stage))

    def add(self, source, name, vals):
        slot = self.values.setdefault((source, name), [])
        for v in vals:
            if v and v not in slot:
                slot.append(v)

    def selected(self, name):
        for source in ('info', 'xmp'):
            vals = self.values.get((source, name), [])
            parsed = [n for v in vals if (n := normalized(v))]
            if len({equivalence(v) for v in parsed}) == 1:
                return parsed[0], source
        return '', ''

    def row(self):
        row, notes, precision_notes = {}, [], []
        for name in FIELDS:
            value, source = self.selected(name)
            row['pdf_' + name], row[name + '_source'] = value, source
            all_dates = set()
            single = {}
            for src in ('info', 'xmp'):
                vals = self.values.get((src, name), [])
                row[f'{src}_{name}_raw'] = (json.dumps(vals, ensure_ascii=False)
                                            if len(vals) > 1 else next(iter(vals), ''))
                valid = {}
                for v in vals:
                    n = normalized(v)
                    if n:
                        valid[equivalence(n)] = n
                    else:
                        notes.append(f'{src} {name} invalid')
                all_dates.update(valid)
                if len(valid) == 1:
                    single[src] = next(iter(valid.values()))
            if len(all_dates) > 1:
                note = minute_precision_note(name, **single) if len(single) == 2 else ''
                if note:
                    precision_notes.append(note)
                else:
                    notes.append(f'{name} values differ')
        count = sum(bool(row['pdf_' + n]) for n in FIELDS)
        if count:
            status = 'ok' if count == 2 else 'partial'
        elif notes:
            status = 'invalid_or_ambiguous_dates'
        elif {'info', 'xmp'} <= self.checked:
            status = 'no_dates'
        else:
            priority = ('resource_changed', 'password_required', 'access_denied', 'full_read_required', 'size_limit',
                        'not_pdf', 'http_error', 'network_error', 'timeout', 'parse_error')
            codes = {e.code for e, _ in self.issues}
            status = next((c for c in priority if c in codes), 'parse_error')
        details = list(dict.fromkeys(f'{stage}: {err}' for err, stage in self.issues))
        if self.checked != {'info', 'xmp'} and count:
            notes.append('metadata check incomplete')
        row.update(pdf_status=status, pdf_review='; '.join(dict.fromkeys(notes)),
                   pdf_parser=', '.join(self.parsers), pdf_detail=' | '.join(details),
                   pdf_precision_note='; '.join(precision_notes))
        return row


def inspect_pdf(stream, evidence, engine, password, strict=True):
    stage = engine
    try:
        stream.seek(0)
        if engine == 'pypdf':
            doc = PdfReader(stream, strict=strict)
            if doc.is_encrypted and not doc.decrypt(password):
                raise Problem('password_required', 'A valid PDF password is required.')
        else:
            parser = PDFParser(stream)
            if isinstance(stream, RangeFile):
                parser.BUFSIZ = min(parser.BUFSIZ, max(32, stream.length // 48))
            doc = PDFDocument(parser, password=password)
        evidence.parsers.append(engine)
    except Exception as exc:
        evidence.issue(exc, stage)
        return
    try:
        info = doc.metadata if engine == 'pypdf' else next(iter(doc.info), {})
        for name, key in zip(FIELDS, ('CreationDate', 'ModDate')):
            if engine == 'pypdf':
                obj = (info or {}).get('/' + key)
                obj = obj.get_object() if hasattr(obj, 'get_object') else obj
            else:
                obj = resolve1(info.get(key))
            evidence.add('info', name, [as_text(obj)])
        evidence.checked.add('info')
    except Exception as exc:
        evidence.issue(exc, stage + ' Info')
    try:
        if engine == 'pypdf':
            obj = doc.root_object.get('/Metadata')
            obj = obj.get_object() if obj is not None else None
        else:
            obj = resolve1(doc.catalog.get('Metadata'))
        if obj is not None:
            packet = miner_xmp_data(obj) if engine == 'pdfminer' else obj.get_data()
            for name, vals in xmp_values(packet).items():
                evidence.add('xmp', name, vals)
        evidence.checked.add('xmp')
    except Exception as exc:
        evidence.issue(exc, stage + ' XMP')


def inspect_both(stream, password, strict):
    evidence = Evidence()
    inspect_pdf(stream, evidence, 'pypdf', password, strict)
    if evidence.issues or not all(evidence.selected(n)[0] for n in FIELDS):
        inspect_pdf(stream, evidence, 'pdfminer', password)
    return evidence


def check_header(data):
    if b'%PDF-' not in data[:HEADER_WINDOW]:
        raise Problem('not_pdf', 'Response lacks a PDF header in the first 1,024 bytes.')


def extract(client, url, allow_full=False, full_cap=64 * MIB, password=''):
    remote = Remote(client, url, allow_full, full_cap)
    evidence = Evidence()
    try:
        try:
            reader = None
            prefix = remote.fetch(0, PREFIX - 1)
            if len(prefix) == remote.size:
                check_header(prefix)
                if remote.transfer != 'full_in_memory':
                    remote.transfer = 'complete_via_ranges'
                evidence = inspect_both(io.BytesIO(prefix), password, strict=False)
            else:
                reader = RangeFile(remote, prefix)
                if b'%PDF-' not in prefix:
                    check_header(reader.read(HEADER_WINDOW))
                evidence = inspect_both(reader, password, strict=True)
            if remote.changed:
                raise Changed()
            # If both stores were read, absent dates are a valid and final finding.
            retry_full = evidence.checked != {'info', 'xmp'} and any(
                err.code in {'parse_error', 'full_read_required'} for err, _ in evidence.issues)
            if not (allow_full and retry_full and reader is not None):
                return result(evidence, remote)
            if reader.cached == reader.length:
                evidence = inspect_both(reader, password, strict=False)
                return result(evidence, remote)
        except NeedFull as exc:
            if not allow_full:
                raise
            evidence.issue(exc, 'range')
        except Changed:
            evidence = Evidence()
            if not allow_full:
                raise
        body = remote.fetch()
        evidence = Evidence()
        check_header(body)
        # A fresh response can be a newer revision. Evaluate both fields afresh.
        evidence = inspect_both(io.BytesIO(body), password, strict=False)
    except Exception as exc:
        if remote.changed:
            evidence = Evidence()
        evidence.issue(exc, 'fetch')
    return result(evidence, remote)


def result(evidence, remote):
    row = evidence.row()
    if row['pdf_created'] or row['pdf_modified']:
        row.update(pdf_date_source='live', pdf_dates_verified_utc=datetime.now(timezone.utc).isoformat(timespec='seconds'))
    row.update(pdf_transfer=remote.transfer, pdf_bytes_read=remote.bytes_read,
               pdf_file_bytes=remote.size, pdf_requests=remote.calls)
    return row


def read_table(path, column):
    link_targets = {}
    if path.suffix.lower() == '.xlsx':
        wb = load_workbook(path, data_only=False, read_only=False)
        try:
            rows = []
            for row_number, cells in enumerate(wb.active.iter_rows()):
                rows.append([c.value for c in cells])
                for j, c in enumerate(cells):
                    if c.hyperlink and c.hyperlink.target:
                        link_targets[(row_number, j)] = c.hyperlink.target
                    elif c.data_type == 'f':
                        # Recognize a literal HYPERLINK target without executing a formula.
                        match = re.match(r'^=HYPERLINK\(\s*"((?:[^"]|"")+)"\s*[,;)]', str(c.value), re.I)
                        if match:
                            link_targets[(row_number, j)] = match[1].replace('""', '"')
        finally:
            wb.close()
    elif path.suffix.lower() == '.csv':
        with path.open(encoding='utf-8-sig', newline='') as handle:
            rows = list(csv.reader(handle))
    else:
        raise ValueError('Choose a CSV or XLSX file.')
    if not rows or not rows[0]:
        raise ValueError('The input needs a header row.')
    headers = [str(v or '').strip() for v in rows[0]]
    normalize = lambda v: re.sub(r'[\s_-]+', '', v).casefold()
    names = [normalize(v) for v in headers]
    wanted = {normalize(column)} if column else {'url', 'pdfurl', 'pdflink', 'link'}
    matches = [i for i, name in enumerate(names) if name in wanted]
    if len(matches) != 1:
        raise ValueError('Use one URL column or specify its exact header with --url-column.')
    if {c.casefold() for c in headers} & set(COLUMNS):
        raise ValueError('Input headers overlap result columns. Choose the original input.')
    body = []
    for i, row in enumerate(rows[1:], start=2):
        if all(v is None or v == '' for v in row):
            continue
        if len(row) > len(headers):
            raise ValueError(f'Input row {i} has more columns than the header.')
        padded = list(row) + [None] * (len(headers) - len(row))
        if (i - 1, matches[0]) in link_targets:
            padded[matches[0]] = link_targets[(i - 1, matches[0])]
        body.append(padded)
    if not body:
        raise ValueError('Add at least one PDF URL below the header.')
    return headers, body, matches[0]


def clean_url(value):
    value = str(value or '').strip()
    try:
        bare = urldefrag(value).url
        parts = urlsplit(bare)
        if (parts.scheme.lower() in {'http', 'https'} and parts.hostname and
                parts.username is None and parts.password is None):
            _ = parts.port  # validate before queueing
            return bare, parts.hostname.lower()
    except ValueError:
        pass
    return '', ''


def batch(url_hosts, client, args, password):
    # Admit jobs round-robin by input hostname. Waiting on one host occupies no worker.
    queues = defaultdict(deque)
    for url, host in url_hosts.items():
        queues[host].append(url)
    ready = deque(queues)
    active = Counter()
    futures, results = {}, {}
    with ThreadPoolExecutor(max_workers=args.workers) as pool:
        while ready or futures:
            while ready and len(futures) < args.workers:
                host = ready.popleft()
                url = queues[host].popleft()
                active[host] += 1
                job = pool.submit(extract, client, url, args.allow_full, args.max_full_mib * MIB, password)
                futures[job] = (host, url)
                if queues[host] and active[host] < args.per_host:
                    ready.append(host)
            done, _ = wait(futures, return_when=FIRST_COMPLETED)
            for job in done:
                host, url = futures.pop(job)
                if queues[host] and active[host] == args.per_host:
                    ready.append(host)
                active[host] -= 1
                results[url] = job.result()
                if len(results) % 100 == 0:
                    print(f'{len(results)}/{len(url_hosts)} unique links processed', flush=True)
    return results


def save_results(path, headers, rows, urls, results):
    wb = Workbook()
    ws = wb.active
    ws.title = 'PDF dates'
    ws.append(headers + list(COLUMNS))
    invalid = dict(pdf_status='invalid_url', pdf_detail='Expected a direct HTTP(S) link.')
    for i, (row, url) in enumerate(zip(rows, urls), start=2):
        data = results.get(url, invalid)
        values = row + [data.get(key) for key in COLUMNS]
        for j, value in enumerate(values, start=1):
            cell = ws.cell(i, j)
            if isinstance(value, str):
                # Treat website data and input formulas as literal spreadsheet text.
                cell.value = ILLEGAL_CHARACTERS_RE.sub('�', value)[:32767]
                cell.data_type = 's'
            else:
                cell.value = value
    for cell in ws[1]:
        cell.font = Font(color='FFFFFF', bold=True)
        cell.fill = PatternFill('solid', fgColor='244560')
        cell.data_type = 's'
    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = ws.dimensions
    for j, title in enumerate(headers + list(COLUMNS), start=1):
        width = 44 if 'url' in title.lower() or 'link' in title.lower() else 24
        if title in ('pdf_created', 'pdf_modified', 'pdf_review', 'pdf_detail', 'pdf_precision_note'):
            width = 38
        ws.column_dimensions[get_column_letter(j)].width = width
    path.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.NamedTemporaryFile(dir=path.parent, suffix='.xlsx', delete=False) as f:
        tmp = Path(f.name)
    try:
        wb.save(tmp)
        os.replace(tmp, path)
    finally:
        tmp.unlink(missing_ok=True)
        wb.close()


def retain_verified_dates(results, previous_csv, url_column):
    """Carry forward dated observations only after a denied or declined read."""
    if not previous_csv.is_file():
        return
    with previous_csv.open(encoding='utf-8-sig', newline='') as f:
        for prior in csv.DictReader(f):
            url, _ = clean_url(prior.get(url_column))
            row = results.get(url)
            if not row or row['pdf_status'] not in {'access_denied', 'full_read_required'}:
                continue
            if row.get('pdf_created') or row.get('pdf_modified'):
                continue
            if not prior.get('pdf_dates_verified_utc') or prior.get('pdf_date_source') not in {'live', 'last_verified'}:
                continue
            if not (prior.get('pdf_created') or prior.get('pdf_modified')):
                continue
            for col in ('pdf_created', 'pdf_modified', 'created_source', 'modified_source',
                        'info_created_raw', 'info_modified_raw', 'xmp_created_raw', 'xmp_modified_raw',
                        'pdf_precision_note', 'pdf_dates_verified_utc'):
                row[col] = prior.get(col, '')
            row['pdf_date_source'] = 'last_verified'
            notice = 'Showing previously verified dates.'
            review = prior.get('pdf_review', '').removeprefix(notice).strip()
            row['pdf_review'] = (notice + ' ' + review).strip()


def tls_verification():
    """Use Windows trust roots unless the user configured a CA bundle for HTTPX."""
    if sys.platform == 'win32' and not (os.getenv('SSL_CERT_FILE') or os.getenv('SSL_CERT_DIR')):
        return ssl.create_default_context()
    return True


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('input', type=Path, help='CSV or XLSX; defaults to links.xlsx, then links.csv',
                        nargs='?', default=None)
    parser.add_argument('-o', '--output', type=Path, default=Path('pdf_dates.xlsx'))
    parser.add_argument('--url-column', help='Header of the URL column')
    parser.add_argument('--allow-full', action='store_true',
                        help='Permit a bounded complete PDF transfer in memory when needed')
    parser.add_argument('--max-full-mib', type=int, default=64)
    parser.add_argument('--workers', type=int, default=12)
    parser.add_argument('--per-host', type=int, default=3)
    parser.add_argument('--previous-results', type=Path, help='Previous output CSV for explicitly labeled last-verified dates')
    args = parser.parse_args()
    if not (1 <= args.workers <= 64 and 1 <= args.per_host <= 64 and 1 <= args.max_full_mib <= 512):
        parser.error('Use 1–64 workers/per-host and 1–512 MiB for the complete-transfer limit.')
    path = args.input or (Path('links.xlsx') if Path('links.xlsx').is_file() else Path('links.csv'))
    if path.resolve() == args.output.resolve() or args.output.suffix.lower() != '.xlsx':
        parser.error('Choose a separate .xlsx output file.')
    try:
        headers, rows, idx = read_table(path, args.url_column)
    except (OSError, ValueError) as exc:
        parser.error(str(exc))
    logging.getLogger('pypdf').setLevel(logging.ERROR)
    logging.getLogger('pdfminer').setLevel(logging.ERROR)
    pairs = [clean_url(row[idx]) for row in rows]
    unique = {url: host for url, host in pairs if url}
    print(f'Processing {len(rows)} rows, {len(unique)} unique HTTP(S) links.', flush=True)
    limits = httpx.Limits(max_connections=args.workers, max_keepalive_connections=args.workers)
    with httpx.Client(verify=tls_verification(), follow_redirects=True, max_redirects=8, limits=limits,
                      headers={'User-Agent': 'PDF-Properties-Reader/1.0'}) as client:
        results = batch(unique, client, args, os.environ.get('PDF_PASSWORD', ''))
    if args.previous_results:
        retain_verified_dates(results, args.previous_results, headers[idx])
    urls = [url for url, _ in pairs]
    save_results(args.output, headers, rows, urls, results)
    totals = Counter(results[u]['pdf_status'] if u else 'invalid_url' for u in urls)
    print(f'Wrote {args.output} ({dict(totals)}).')


if __name__ == '__main__':
    main()
