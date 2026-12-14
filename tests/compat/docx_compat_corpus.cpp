#include "compat_support.h"

#include <iostream>
#include <string>

using namespace huxerui;
using namespace huxerui::office;

namespace office_compat {

namespace {

Bytes BuildComplexExternalDocx() {
  ZipBuilder z;
  z.AddText("[Content_Types].xml",
            R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
  <Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>
  <Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
  <Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>
  <Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>
  <Override PartName="/word/endnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml"/>
  <Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
  <Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
</Types>)");

  z.AddText("_rels/.rels",
            R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>)");

  z.AddText("docProps/core.xml",
            R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
                   xmlns:dc="http://purl.org/dc/elements/1.1/">
  <dc:title>Q4 Architecture &amp; Legal Review</dc:title>
  <dc:creator>Enterprise Author</dc:creator>
  <dc:language>zh-CN</dc:language>
</cp:coreProperties>)");

  z.AddText("docProps/app.xml",
            R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">
  <Application>Microsoft Office Word</Application>
  <AppVersion>16.0000</AppVersion>
  <Company>HuxerUI Corp</Company>
</Properties>)");

  z.AddText("word/_rels/document.xml.rels",
            R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rIdNum" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>
  <Relationship Id="rIdHdr" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>
  <Relationship Id="rIdFtr" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>
  <Relationship Id="rIdFn" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/>
  <Relationship Id="rIdEn" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes" Target="endnotes.xml"/>
  <Relationship Id="rIdCmt" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/>
  <Relationship Id="rIdImg1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/logo.png"/>
  <Relationship Id="rIdLink1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://huxerui.dev/spec" TargetMode="External"/>
</Relationships>)");

  z.AddText("word/styles.xml",
            R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/>
    <w:pPr><w:spacing w:after="160" w:line="276" w:lineRule="auto"/></w:pPr>
    <w:rPr><w:rFonts w:ascii="Calibri" w:eastAsia="Microsoft YaHei"/><w:sz w:val="22"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading1">
    <w:name w:val="heading 1"/>
    <w:basedOn w:val="Normal"/>
    <w:pPr><w:outlineLvl w:val="0"/><w:keepNext/></w:pPr>
    <w:rPr><w:b/><w:color w:val="1E3A8A"/><w:sz w:val="36"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="BodyIndent">
    <w:name w:val="Body Indent"/>
    <w:basedOn w:val="Normal"/>
    <w:pPr><w:ind w:left="480" w:firstLine="420"/></w:pPr>
    <w:rPr><w:color w:val="334155"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="LegalClause">
    <w:name w:val="Legal Clause"/>
    <w:basedOn w:val="BodyIndent"/>
    <w:rPr><w:i/></w:rPr>
  </w:style>
</w:styles>)");

  z.AddText("word/numbering.xml",
            R"XML(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:abstractNum w:abstractNumId="1">
    <w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>
    <w:lvl w:ilvl="1"><w:numFmt w:val="lowerLetter"/><w:lvlText w:val="%2)"/></w:lvl>
  </w:abstractNum>
  <w:abstractNum w:abstractNumId="2">
    <w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/></w:lvl>
  </w:abstractNum>
  <w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>
  <w:num w:numId="2"><w:abstractNumId w:val="2"/></w:num>
</w:numbering>)XML");

  z.AddText("word/header1.xml",
            R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p><w:r><w:t>CONFIDENTIAL - HuxerUI Architecture</w:t></w:r></w:p>
</w:hdr>)");

  z.AddText("word/footer1.xml",
            R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p><w:r><w:t>Page </w:t></w:r><w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple><w:r><w:t> of </w:t></w:r><w:fldSimple w:instr=" NUMPAGES "><w:r><w:t>2</w:t></w:r></w:fldSimple></w:p>
</w:ftr>)");

  z.AddText("word/footnotes.xml",
            R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:footnote w:id="1"><w:p><w:r><w:t>Verified against ECMA-376 5th Edition.</w:t></w:r></w:p></w:footnote>
</w:footnotes>)");

  z.AddText("word/endnotes.xml",
            R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:endnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:endnote w:id="1"><w:p><w:r><w:t>Endnote reference for Appendix A.</w:t></w:r></w:p></w:endnote>
</w:endnotes>)");

  z.AddText("word/comments.xml",
            R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:comment w:id="10" w:author="Alice Legal" w:date="2026-12-01T10:00:00Z">
    <w:p><w:r><w:t>Please double-check clause 2.1 liability cap.</w:t></w:r></w:p>
  </w:comment>
</w:comments>)");

  z.AddBytes("word/media/logo.png", SamplePng1x1(), false);

  z.AddText("word/document.xml",
            R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
            xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"
            xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
            xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
            xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
  <w:body>
    <w:p>
      <w:pPr><w:pStyle w:val="Heading1"/></w:pPr>
      <w:bookmarkStart w:id="0" w:name="sec_overview"/>
      <w:r><w:t>1. Executive Overview 总体概述</w:t></w:r>
      <w:bookmarkEnd w:id="0"/>
    </w:p>
    <w:p>
      <w:pPr>
        <w:pStyle w:val="LegalClause"/>
        <w:tabs><w:tab w:val="right" w:leader="dot" w:pos="8640"/></w:tabs>
      </w:pPr>
      <w:commentRangeStart w:id="10"/>
      <w:r><w:t xml:space="preserve">Liability cap is </w:t></w:r>
      <w:del w:id="1" w:author="Bob"><w:r><w:delText>$100k</w:delText></w:r></w:del>
      <w:ins w:id="2" w:author="Alice"><w:r><w:t>$250k</w:t></w:r></w:ins>
      <w:commentRangeEnd w:id="10"/>
      <w:r><w:commentReference w:id="10"/></w:r>
      <w:r><w:footnoteReference w:id="1"/></w:r>
      <w:r><w:endnoteReference w:id="1"/></w:r>
      <w:r><w:tab/><w:t>Clause 2.1</w:t></w:r>
    </w:p>
    <w:p>
      <w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>
      <w:hyperlink r:id="rIdLink1"><w:r><w:t>Read Technical Specification</w:t></w:r></w:hyperlink>
    </w:p>
    <w:p>
      <w:pPr><w:numPr><w:ilvl w:val="1"/><w:numId w:val="1"/></w:numPr></w:pPr>
      <w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:t>2</w:t></w:r>
      <w:r><w:t> Nested ordered item with superscript and </w:t></w:r>
      <w:r><w:rPr><w:highlight w:val="yellow"/><w:u w:val="single"/><w:strike/></w:rPr><w:t>highlighted strike</w:t></w:r>
    </w:p>
    <w:p>
      <m:oMathPara>
        <m:oMath>
          <m:f>
            <m:num><m:r><m:t>-b ± √(b^2 - 4ac)</m:t></m:r></m:num>
            <m:den><m:r><m:t>2a</m:t></m:r></m:den>
          </m:f>
        </m:oMath>
      </m:oMathPara>
    </w:p>
    <w:p>
      <w:r>
        <w:drawing>
          <wp:anchor>
            <wp:extent cx="1828800" cy="914400"/>
            <wp:wrapSquare wrapText="bothSides"/>
            <wp:docPr id="1" name="CorpLogo" descr="Company Logo"/>
            <a:graphic>
              <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
                <pic:pic>
                  <pic:blipFill><a:blip r:embed="rIdImg1"/></pic:blipFill>
                </pic:pic>
              </a:graphicData>
            </a:graphic>
          </wp:anchor>
        </w:drawing>
      </w:r>
    </w:p>
    <w:sdt>
      <w:sdtContent>
        <w:p><w:r><w:t>Inside Structured Document Tag (SDT)</w:t></w:r></w:p>
      </w:sdtContent>
    </w:sdt>
    <w:tbl>
      <w:tblPr>
        <w:tblBorders>
          <w:top w:val="single" w:sz="8" w:color="1E3A8A"/>
          <w:bottom w:val="double" w:sz="6" w:color="1E3A8A"/>
        </w:tblBorders>
      </w:tblPr>
      <w:tblGrid><w:gridCol w:w="2880"/><w:gridCol w:w="2880"/><w:gridCol w:w="2880"/></w:tblGrid>
      <w:tr>
        <w:trPr><w:tblHeader/><w:trHeight w:val="420" w:hRule="exact"/></w:trPr>
        <w:tc><w:tcPr><w:gridSpan w:val="2"/><w:shd w:fill="DBEAFE"/></w:tcPr><w:p><w:r><w:t>Merged Header</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:shd w:fill="DBEAFE"/></w:tcPr><w:p><w:r><w:t>Status</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:tcPr><w:vMerge w:val="restart"/></w:tcPr><w:p><w:r><w:t>Group A</w:t></w:r></w:p></w:tc>
        <w:tc>
          <w:p><w:r><w:t>Outer Cell</w:t></w:r></w:p>
          <w:tbl>
            <w:tr><w:tc><w:p><w:r><w:t>Nested Cell L2</w:t></w:r></w:p></w:tc></w:tr>
          </w:tbl>
        </w:tc>
        <w:tc><w:p><w:r><w:t>OK</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p/></w:tc>
        <w:tc><w:p><w:r><w:t>Row 3 Col 2</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>Pending</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>
    <w:p>
      <w:pPr>
        <w:sectPr>
          <w:headerReference w:type="default" r:id="rIdHdr"/>
          <w:footerReference w:type="default" r:id="rIdFtr"/>
          <w:pgSz w:w="11906" w:h="16838"/>
          <w:pgMar w:top="1440" w:right="1800" w:bottom="1440" w:left="1800"/>
        </w:sectPr>
      </w:pPr>
      <w:r><w:t>End of Portrait Section 1</w:t></w:r>
    </w:p>
    <w:p><w:r><w:t>Landscape Section 2 (2 Columns) 横向双栏节</w:t></w:r></w:p>
    <w:sectPr>
      <w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/>
      <w:pgMar w:top="1080" w:right="1080" w:bottom="1080" w:left="1080"/>
      <w:cols w:num="2"/>
    </w:sectPr>
  </w:body>
</w:document>)");

  return z.Build();
}

Bytes BuildWpsQuirkDocx() {
  // WPS Office quirks: Windows backslashes, UTF-8 BOM, mixed-case entry paths,
  // KSOProductBuildVer custom property, missing Content_Types override for document.xml
  ZipBuilder z;
  z.AddText("[Content_Types].xml",
            R"(<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
</Types>)");
  z.AddText("_rels\\.rels",
            R"(<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="Word\Document.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties" Target="docProps\custom.xml"/>
</Relationships>)");
  z.AddText("docProps\\custom.xml",
            R"(<?xml version="1.0" encoding="UTF-8"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties"
            xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">
  <property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="KSOProductBuildVer">
    <vt:lpwstr>2052-12.1.0.16729</vt:lpwstr>
  </property>
</Properties>)");
  z.AddText("Word\\Document.xml",
            "\xEF\xBB\xBF"
            R"(<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p><w:r><w:t>WPS 反斜杠路径与 BOM 兼容正文</w:t></w:r></w:p>
  </w:body>
</w:document>)");
  return z.BuildRaw();
}

void TestExternalComplexDocxPipeline() {
  std::cout << "  [DOCX] Complex External Document (Styles, Multi-Section, Nested Table, OMML, SDT, Tracked)...\n";
  const Bytes raw = BuildComplexExternalDocx();
  ParseOptions popts;
  popts.extract_media_bytes = true;
  auto opened = OfficeDocument::Open(raw, popts);
  EXPECT(opened.Succeeded());
  if (!opened.Succeeded()) return;

  const OfficeDocument& doc = opened.Value();
  const WordDocument* w = doc.AsWord();
  EXPECT(w != nullptr);
  EXPECT(doc.Metadata().title == "Q4 Architecture & Legal Review");
  EXPECT(doc.Metadata().creator == "Enterprise Author");
  EXPECT(doc.Producer().producer == DocumentProducer::MicrosoftOffice);
  EXPECT(w->sections.size() >= 2);
  EXPECT(w->sections.back().landscape);
  EXPECT(w->sections.back().columns == 2);
  EXPECT(!w->footnotes.empty());
  EXPECT(!w->endnotes.empty());
  EXPECT(!w->comments.empty());
  EXPECT(!w->tracked_changes.empty());

  const std::string plain = OfficeExporter::ToPlainText(doc);
  EXPECT(Contains(plain, "Executive Overview"));
  EXPECT(Contains(plain, "$250k"));
  EXPECT(Contains(plain, "Inside Structured Document Tag"));
  EXPECT(Contains(plain, "Nested Cell L2"));
  EXPECT(Contains(plain, "Landscape Section 2"));

  // Check multi-level style inheritance: LegalClause -> BodyIndent -> Normal
  bool found_legal = false;
  bool found_omml = false;
  bool found_table = false;
  bool found_img = false;
  for (const auto& b : w->blocks) {
    if (b.kind == BlockKind::Paragraph) {
      if (b.paragraph.style_id == "LegalClause") {
        found_legal = true;
        EXPECT(b.paragraph.indent_left_pt > 20.0);
        EXPECT(b.paragraph.first_line_indent_pt > 15.0);
        EXPECT(!b.paragraph.tab_stops.empty());
      }
      if (!b.paragraph.math_expressions.empty()) found_omml = true;
    } else if (b.kind == BlockKind::Table) {
      found_table = true;
      EXPECT(b.table.rows.size() == 3);
      EXPECT(b.table.rows[0].is_header_row);
      EXPECT(b.table.rows[0].cells[0].col_span == 2);
      EXPECT(b.table.rows[1].cells[0].row_span == 2);
      EXPECT(!b.table.rows[1].cells[1].nested_tables.empty());
    } else if (b.kind == BlockKind::Image) {
      found_img = true;
      EXPECT(b.image_wrap == ImageWrapMode::SquareLeft || b.image_wrap == ImageWrapMode::SquareRight);
    }
  }
  EXPECT(found_legal);
  EXPECT(found_omml);
  EXPECT(found_table);
  EXPECT(found_img);

  // Streaming WordReader consistency
  auto pkg = OfficePackage::Open(raw);
  EXPECT(pkg.Succeeded());
  auto reader = pkg.Value().OpenWordReader();
  EXPECT(reader.Succeeded());
  std::size_t streamed_blocks = 0;
  auto sr = reader.Value().StreamBlocks([&](const DocumentBlock&) { ++streamed_blocks; return true; });
  EXPECT(sr.Succeeded() && streamed_blocks >= 6);

  // Markdown, JSON, LLM Chunking (DOM + Streaming), PDF Export
  const std::string md = OfficeExporter::ToMarkdown(doc);
  EXPECT(Contains(md, "# 1. Executive Overview"));
  EXPECT(Contains(md, "Merged Header"));
  const std::string js = OfficeExporter::ToJson(doc);
  EXPECT(Contains(js, "Q4 Architecture"));
  auto chunks = DocumentChunker().Chunk(doc);
  EXPECT(!chunks.empty());
  std::size_t streamed_chunks = 0;
  EXPECT(DocumentChunker().StreamChunks(pkg.Value(), [&](DocumentChunk) { ++streamed_chunks; return true; }).Succeeded());
  EXPECT(streamed_chunks >= 1);
  auto pdf = OfficeExporter::ToPdf(doc);
  EXPECT(pdf.Succeeded() && pdf.Value().size() > 800);

  // Interactive edit + Undo/Redo + SaveToBytes + Reopen round-trip
  OfficeController ctrl(std::move(opened.Value()));
  EXPECT(ctrl.Word().InsertParagraphAfter(0, "Added during compatibility audit").has_value());
  EXPECT(ctrl.Word().AcceptAllTrackedChanges());
  auto saved = ctrl.Document()->SaveToBytes();
  EXPECT(saved.Succeeded());
  auto reopened = OfficeDocument::Open(saved.Value(), popts);
  EXPECT(reopened.Succeeded());
  const std::string rt_plain = OfficeExporter::ToPlainText(reopened.Value());
  EXPECT(Contains(rt_plain, "Added during compatibility audit"));
  EXPECT(Contains(rt_plain, "Nested Cell L2"));
  EXPECT(Contains(rt_plain, "CONFIDENTIAL") || !reopened.Value().AsWord()->header_text.empty());
}

void TestWpsQuirkDocx() {
  std::cout << "  [DOCX] WPS Backslash Paths, UTF-8 BOM, Mixed-Case & KSO Detection...\n";
  const Bytes raw = BuildWpsQuirkDocx();
  auto opened = OfficeDocument::Open(raw);
  EXPECT(opened.Succeeded());
  if (!opened.Succeeded()) return;
  EXPECT(opened.Value().Producer().producer == DocumentProducer::WpsOffice);
  EXPECT(opened.Value().Producer().has_wps_extensions);
  EXPECT(Contains(OfficeExporter::ToPlainText(opened.Value()), "WPS 反斜杠路径与 BOM 兼容正文"));
}

} // namespace

TEST_CASE("Compat DOCX: External complex document pipeline", "[compat][docx]") {
  TestExternalComplexDocxPipeline();
}

TEST_CASE("Compat DOCX: WPS backslash paths, BOM, and KSO detection", "[compat][docx][wps]") {
  TestWpsQuirkDocx();
}

} // namespace office_compat
