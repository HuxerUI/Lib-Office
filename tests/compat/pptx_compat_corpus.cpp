#include "compat_support.h"

#include <iostream>
#include <string>

using namespace huxerui;
using namespace huxerui::office;

namespace office_compat {

namespace {

Bytes BuildComplexExternalPptx() {
  ZipBuilder z;
  z.AddText("[Content_Types].xml",
            R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  <Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
  <Override PartName="/ppt/slides/slide2.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
  <Override PartName="/ppt/notesSlides/notesSlide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
  <Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>
  <Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
  <Override PartName="/ppt/diagrams/data1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.diagramData+xml"/>
</Types>)");

  z.AddText("_rels/.rels",
            R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
</Relationships>)");

  z.AddText("ppt/_rels/presentation.xml.rels",
            R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdM1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>
  <Relationship Id="rIdS1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/>
  <Relationship Id="rIdS2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide2.xml"/>
</Relationships>)");

  z.AddText("ppt/presentation.xml",
            R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rIdM1"/></p:sldMasterIdLst>
  <p:sldIdLst>
    <p:sldId id="256" r:id="rIdS1"/>
    <p:sldId id="257" r:id="rIdS2"/>
  </p:sldIdLst>
  <p:sldSz cx="12192000" cy="6858000"/>
</p:presentation>)");

  z.AddText("ppt/theme/theme1.xml",
            R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="CorpTheme">
  <a:themeElements>
    <a:clrScheme name="Corp">
      <a:dk1><a:srgbClr val="111827"/></a:dk1>
      <a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>
      <a:dk2><a:srgbClr val="1F2937"/></a:dk2>
      <a:lt2><a:srgbClr val="F3F4F6"/></a:lt2>
      <a:accent1><a:srgbClr val="2563EB"/></a:accent1>
      <a:accent2><a:srgbClr val="059669"/></a:accent2>
      <a:accent3><a:srgbClr val="D97706"/></a:accent3>
      <a:accent4><a:srgbClr val="7C3AED"/></a:accent4>
      <a:accent5><a:srgbClr val="DB2777"/></a:accent5>
      <a:accent6><a:srgbClr val="0891B2"/></a:accent6>
      <a:hlink><a:srgbClr val="1D4ED8"/></a:hlink>
      <a:folHlink><a:srgbClr val="6D28D9"/></a:folHlink>
    </a:clrScheme>
  </a:themeElements>
</a:theme>)");

  z.AddText("ppt/slideMasters/_rels/slideMaster1.xml.rels",
            R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdT1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>
  <Relationship Id="rIdL1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
</Relationships>)");

  z.AddText("ppt/slideMasters/slideMaster1.xml",
            R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldMaster xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
             xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <p:cSld>
    <p:bg><p:bgPr><a:solidFill><a:schemeClr val="lt2"/></a:solidFill></p:bgPr></p:bg>
    <p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree>
  </p:cSld>
</p:sldMaster>)");

  z.AddText("ppt/slideLayouts/_rels/slideLayout1.xml.rels",
            R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdM1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>
</Relationships>)");

  z.AddText("ppt/slideLayouts/slideLayout1.xml",
            R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
             xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="LayoutTitle"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="457200" y="274638"/><a:ext cx="11277600" cy="900000"/></a:xfrm></p:spPr>
      </p:sp>
    </p:spTree>
  </p:cSld>
</p:sldLayout>)");

  z.AddText("ppt/diagrams/data1.xml",
            R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<dgm:dataModel xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram"
               xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <dgm:ptLst>
    <dgm:pt modelId="0" type="doc"/>
    <dgm:pt modelId="1" type="node"><dgm:t><a:p><a:r><a:t>Discover</a:t></a:r></a:p></dgm:t></dgm:pt>
    <dgm:pt modelId="2" type="node"><dgm:t><a:p><a:r><a:t>Design</a:t></a:r></a:p></dgm:t></dgm:pt>
    <dgm:pt modelId="3" type="node"><dgm:t><a:p><a:r><a:t>Deliver</a:t></a:r></a:p></dgm:t></dgm:pt>
  </dgm:ptLst>
</dgm:dataModel>)");

  z.AddBytes("ppt/media/img1.png", SamplePng1x1(), false);

  z.AddText("ppt/slides/_rels/slide1.xml.rels",
            R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdL1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rIdNotes" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide" Target="../notesSlides/notesSlide1.xml"/>
  <Relationship Id="rIdImg" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/img1.png"/>
  <Relationship Id="rIdDm" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramData" Target="../diagrams/data1.xml"/>
</Relationships>)");

  z.AddText("ppt/notesSlides/notesSlide1.xml",
            R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:notes xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
         xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <p:cSld><p:spTree>
    <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>
    <p:sp>
      <p:nvSpPr><p:cNvPr id="2" name="Notes"/><p:cNvSpPr/><p:nvPr><p:ph type="body"/></p:nvPr></p:nvSpPr>
      <p:txBody><a:bodyPr/><a:p><a:r><a:t>Speaker note: emphasize 3-stage pipeline.</a:t></a:r></a:p></p:txBody>
    </p:sp>
  </p:spTree></p:cSld>
</p:notes>)");

  z.AddText("ppt/slides/slide1.xml",
            R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
       xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
       xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
       xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Title 1"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>
        <p:txBody><a:bodyPr/><a:p><a:r><a:t>Product Roadmap 路线图</a:t></a:r></a:p></p:txBody>
      </p:sp>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="3" name="CustomWave"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr>
          <a:xfrm><a:off x="600000" y="1400000"/><a:ext cx="2400000" cy="1200000"/></a:xfrm>
          <a:custGeom>
            <a:pathLst>
              <a:path w="100" h="100">
                <a:moveTo><a:pt x="0" y="50"/></a:moveTo>
                <a:cubicBezTo><a:pt x="33" y="0"/><a:pt x="66" y="100"/><a:pt x="100" y="50"/></a:cubicBezTo>
                <a:lnTo><a:pt x="100" y="100"/></a:lnTo>
                <a:lnTo><a:pt x="0" y="100"/></a:lnTo>
                <a:close/>
              </a:path>
            </a:pathLst>
          </a:custGeom>
          <a:solidFill><a:schemeClr val="accent1"/></a:solidFill>
        </p:spPr>
      </p:sp>
      <p:grpSp>
        <p:nvGrpSpPr><p:cNvPr id="4" name="OuterGroup"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
        <p:grpSpPr>
          <a:xfrm><a:off x="3600000" y="1400000"/><a:ext cx="3600000" cy="1200000"/>
            <a:chOff x="0" y="0"/><a:chExt cx="3600000" cy="1200000"/></a:xfrm>
        </p:grpSpPr>
        <p:grpSp>
          <p:nvGrpSpPr><p:cNvPr id="5" name="InnerGroup"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
          <p:grpSpPr>
            <a:xfrm><a:off x="0" y="0"/><a:ext cx="1800000" cy="1200000"/>
              <a:chOff x="0" y="0"/><a:chExt cx="1800000" cy="1200000"/></a:xfrm>
          </p:grpSpPr>
          <p:sp>
            <p:nvSpPr><p:cNvPr id="6" name="DeepLeaf"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
            <p:spPr><a:xfrm><a:off x="100000" y="100000"/><a:ext cx="1400000" cy="800000"/></a:xfrm></p:spPr>
            <p:txBody><a:bodyPr/><a:p><a:r><a:t>Nested Group Leaf</a:t></a:r></a:p></p:txBody>
          </p:sp>
        </p:grpSp>
      </p:grpSp>
      <p:graphicFrame>
        <p:nvGraphicFramePr><p:cNvPr id="7" name="SmartArt1"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
        <p:xfrm><a:off x="600000" y="3000000"/><a:ext cx="8000000" cy="1800000"/></p:xfrm>
        <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram">
          <dgm:relIds r:dm="rIdDm"/>
        </a:graphicData></a:graphic>
      </p:graphicFrame>
      <p:pic>
        <p:nvPicPr><p:cNvPr id="8" name="BannerPic" descr="Cropped Banner"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>
        <p:blipFill><a:blip r:embed="rIdImg"/><a:srcRect l="10000" r="10000" t="0" b="0"/></p:blipFill>
        <p:spPr><a:xfrm><a:off x="9000000" y="3000000"/><a:ext cx="2000000" cy="1500000"/></a:xfrm></p:spPr>
      </p:pic>
    </p:spTree>
  </p:cSld>
</p:sld>)");

  z.AddText("ppt/slides/_rels/slide2.xml.rels",
            R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdL1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
</Relationships>)");

  z.AddText("ppt/slides/slide2.xml",
            R"(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
       xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" show="0">
  <p:cSld><p:spTree>
    <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>
    <p:sp>
      <p:nvSpPr><p:cNvPr id="2" name="HiddenSlideTitle"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
      <p:spPr><a:xfrm><a:off x="500000" y="500000"/><a:ext cx="5000000" cy="1000000"/></a:xfrm></p:spPr>
      <p:txBody><a:bodyPr/><a:p><a:r><a:t>Appendix Backup Slide</a:t></a:r></a:p></p:txBody>
    </p:sp>
  </p:spTree></p:cSld>
</p:sld>)");

  return z.Build();
}

void TestExternalComplexPptxPipeline() {
  std::cout << "  [PPTX] Master/Layout Inheritance, CustomGeom, Nested Groups, SmartArt, Notes, Hidden Slide...\n";
  const Bytes raw = BuildComplexExternalPptx();
  ParseOptions popts;
  popts.extract_media_bytes = true;
  auto opened = OfficeDocument::Open(raw, popts);
  EXPECT(opened.Succeeded());
  if (!opened.Succeeded()) return;

  const Presentation* pres = opened.Value().AsPresentation();
  EXPECT(pres != nullptr && pres->slides.size() == 2);
  EXPECT(pres->slides[0].title == "Product Roadmap 路线图");
  EXPECT(Contains(pres->slides[0].NotesText(), "3-stage pipeline"));
  EXPECT(pres->slides[1].hidden);
  EXPECT(pres->slides[0].inherited_background_rgb == "F3F4F6"); // inherited from Master lt2 theme color!

  bool found_custom = false, found_group = false, found_smartart = false, found_crop_pic = false;
  for (const auto& el : pres->slides[0].elements) {
    if (!el.custom_paths.empty()) {
      found_custom = true;
      EXPECT(el.fill_rgb == "2563EB"); // resolved accent1
    }
    if (el.kind == SlideElementKind::Group && !el.children.empty()) {
      found_group = true;
      EXPECT(el.children[0].kind == SlideElementKind::Group && !el.children[0].children.empty());
    }
    if (el.kind == SlideElementKind::Diagram) {
      found_smartart = true;
      EXPECT(el.children.size() == 3);
    }
    if (el.kind == SlideElementKind::Picture) {
      found_crop_pic = true;
      EXPECT(Near(el.crop.left, 0.1, 0.01) && Near(el.crop.right, 0.1, 0.01));
    }
  }
  EXPECT(found_custom && found_group && found_smartart && found_crop_pic);

  // Lazy PresentationReader check
  auto pkg = OfficePackage::Open(raw);
  EXPECT(pkg.Succeeded());
  auto reader = pkg.Value().OpenPresentationReader();
  EXPECT(reader.Succeeded() && reader.Value().SlideCount() == 2);
  auto lazy_s1 = reader.Value().ReadSlide(0);
  EXPECT(lazy_s1.Succeeded() && lazy_s1.Value().title == "Product Roadmap 路线图");

  // Exports: Markdown, JSON, PDF (standard + 4-up handout), PNG
  const std::string md = OfficeExporter::ToMarkdown(opened.Value());
  EXPECT(Contains(md, "Product Roadmap"));
  EXPECT(Contains(md, "Discover") && Contains(md, "Deliver"));
  auto pdf = OfficeExporter::ToPdf(opened.Value());
  EXPECT(pdf.Succeeded() && pdf.Value().size() > 600);
  PdfExportOptions hopt;
  hopt.handout_slides_per_page = 4;
  auto hpdf = OfficeExporter::ToPdf(opened.Value(), hopt);
  EXPECT(hpdf.Succeeded());
  auto png = OfficeExporter::SlideToPng(opened.Value(), 0, 640, 360);
  EXPECT(png.Succeeded() && png.Value().size() > 100);

  // Interactive edits + round-trip
  OfficeController ctrl(std::move(opened.Value()));
  EXPECT(ctrl.Presentation().AddShape(SlideShapeKind::Star5, "KPI Star"));
  EXPECT(ctrl.Presentation().SetTransition(SlideTransitionEffect::Morph));
  auto saved = ctrl.Document()->SaveToBytes();
  EXPECT(saved.Succeeded());
  auto reopened = OfficeDocument::Open(saved.Value(), popts);
  EXPECT(reopened.Succeeded());
  EXPECT(reopened.Value().AsPresentation()->slides[0].transition == SlideTransitionEffect::Morph);
  EXPECT(Contains(OfficeExporter::ToPlainText(reopened.Value()), "KPI Star"));
}

} // namespace

TEST_CASE("Compat PPTX: Master/layout inheritance, custom geom, nested groups, SmartArt, and exports", "[compat][pptx]") {
  TestExternalComplexPptxPipeline();
}

} // namespace office_compat
