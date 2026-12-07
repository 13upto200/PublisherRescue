"""Fixtures helper for automated integration and E2E testing."""

from __future__ import annotations

from pathlib import Path
from xml.sax.saxutils import escape
import zipfile

from .core import OLE2_SIGNATURE


def create_sample_odg_fixture(
    target_path: str | Path,
    paragraphs: tuple[str, ...] = (
        "Sommerfest Musterstadt 2026 - Einladung zur Vereinsfeier",
        "Für Rückfragen: Straßburgstraße 12, Größe und Übersicht",
    ),
) -> Path:
    """Creates a minimal valid OpenDocument Drawing (.odg) fixture with real German text."""
    out = Path(target_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    text_nodes = "\n".join(f"            <text:p>{escape(line)}</text:p>" for line in paragraphs)
    content_xml = f"""<?xml version="1.0" encoding="UTF-8"?>
<office:document-content
    xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
    xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0"
    xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
    xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0"
    xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0"
    xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"
    office:version="1.2">
  <office:automatic-styles>
    <style:page-layout style:name="PM1">
      <style:page-layout-properties fo:page-width="21cm" fo:page-height="29.7cm"
          fo:margin-top="1.5cm" fo:margin-bottom="1.5cm" fo:margin-left="1.5cm" fo:margin-right="1.5cm"/>
    </style:page-layout>
    <style:style style:name="dp1" style:family="drawing-page"/>
  </office:automatic-styles>
  <office:master-styles>
    <style:master-page style:name="Default" style:page-layout-name="PM1"/>
  </office:master-styles>
  <office:body>
    <office:drawing>
      <draw:page draw:name="page1" draw:style-name="dp1" draw:master-page-name="Default">
        <draw:frame svg:width="17cm" svg:height="5cm" svg:x="2cm" svg:y="3cm">
          <draw:text-box>
{text_nodes}
          </draw:text-box>
        </draw:frame>
      </draw:page>
    </office:drawing>
  </office:body>
</office:document-content>
"""
    manifest_xml = """<?xml version="1.0" encoding="UTF-8"?>
<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.2">
  <manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.graphics"/>
  <manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/>
</manifest:manifest>
"""
    with zipfile.ZipFile(out, "w") as zf:
        zf.writestr("mimetype", "application/vnd.oasis.opendocument.graphics", compress_type=zipfile.ZIP_STORED)
        zf.writestr("content.xml", content_xml, compress_type=zipfile.ZIP_DEFLATED)
        zf.writestr("META-INF/manifest.xml", manifest_xml, compress_type=zipfile.ZIP_DEFLATED)
    return out


def create_dummy_ole2_pub_header_file(target_path: str | Path, payload: bytes = b"PUB-TEST-PAYLOAD") -> Path:
    """Creates a binary file starting with the 8-byte OLE2 CFB signature for scan/gate unit tests."""
    out = Path(target_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_bytes(OLE2_SIGNATURE + b"\x00" * 504 + payload)
    return out
