"""Offline regression tests; integration tests need the supplied template and Pandoc."""
from copy import deepcopy
import json
import os
from pathlib import Path
import runpy
import shutil
import sys
import tempfile
import unittest
from unittest.mock import patch
from zipfile import ZipFile

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import compile_word as c


def record(key, item="ABCDEFGH", library="groups/5808658"):
    return {"key": item, "data": {"citationKey": key}, "links": {"alternate": {"href": f"https://www.zotero.org/{library}/items/{item}"}}}


def reference(key):
    uri = f"http://zotero.org/groups/5808658/items/{key.upper():0<8}"
    return {"key": key, "uri": uri, "item_key": key.upper(), "library": "/api/groups/5808658",
            "itemData": {"id": key, "citation-key": key, "type": "article-journal", "title": "Test " + key,
                         "author": [{"family": "Author" + key, "given": "A"}], "issued": {"date-parts": [[2020]]},
                         "container-title": "Test Journal", "volume": "1", "page": "1-2"}}


def layout_template(path, paragraphs):
    """Copy the bundled template, replacing its body with (style, text) paragraphs."""
    with ZipFile(c.HERE / "templates" / "JMIR.docx") as z:
        parts = {name: z.read(name) for name in z.namelist()}
    doc = c.parse(parts["word/document.xml"])
    body = doc.find("w:body", c.NS)
    for element in list(body)[:-1]:
        body.remove(element)
    for style, value in paragraphs:
        p = c.ET.Element(c.q("p"))
        if style:
            c.child(c.child(p, "pPr"), "pStyle", val=style)
        c.child(c.child(p, "r"), "t").text = value
        body.insert(len(body) - 1, p)
    parts["word/document.xml"] = c.xml(doc)
    with ZipFile(path, "w") as z:
        for name, data in parts.items():
            z.writestr(name, data)
    return path


ARTICLE = [("Title", "{{title}}"), (None, "{{authors}}"), ("Heading1", "{{abstract}}"), ("Heading1", "{{n}} {{section}}"),
           ("Heading2", "{{n}} {{subsection}}"), ("Heading3", "{{n}} {{subsubsection}}"), ("Heading1", "{{references}}"),
           ("Heading1", "{{n:A}} {{appendix}}"), ("Normal", "Sample text after the placeholders is ignored.")]


def layout(paragraphs):
    with tempfile.TemporaryDirectory() as directory:
        return c.read_template(layout_template(Path(directory) / "t.docx", paragraphs))["layout"]


JMIR_LAYOUT = c.read_template(c.HERE / "templates" / "JMIR.docx")["layout"]


class SourceTests(unittest.TestCase):
    def test_bundled_template_has_layout_and_no_content(self):
        template = c.read_template(c.HERE / "templates" / "JMIR.docx")
        doc = template["doc"]
        texts = ["".join(p.xpath(".//w:t/text()", namespaces=c.NS)) for p in doc.findall("w:body/w:p", c.NS)]
        self.assertEqual([t for t in texts if "{{" not in t], ["Original Paper"])
        self.assertEqual(set(template["layout"]["roles"]), set(c.ROLES))
        self.assertFalse(doc.findall(".//w:instrText", c.NS))
        self.assertFalse(any("/media/" in name for name in template["parts"]))
        props = c.parse(template["parts"]["docProps/custom.xml"])
        self.assertTrue(all(p.get("name").startswith("ZOTERO_PREF_") for p in props))
        styles = c.parse(template["parts"]["word/styles.xml"])
        self.assertTrue({"Normal", "Heading1", "JMIRTable", "TableCaption", "ImageCaption", "Bibliography"}.issubset({s.get(c.q("styleId")) for s in styles}))

    def test_layout_wrappers_preserve_nested_content(self):
        source = r"\makebox[\textwidth][c]{\resizebox{2cm}{!}{\textbf{A} & B}}"
        self.assertEqual(c.preprocess(source), r"\textbf{A} & B")
        self.assertEqual(c.preprocess(r"A \\ \cline{2-5} B \\ \cmidrule(lr){1-2}"), "A \\\\  B \\\\ ")

    def test_verbatim_not_interpreted(self):
        source = "\\begin{Verbatim}\n100% literal \\input{not-a-file}\n\\makebox{literal}\n\\end{Verbatim}"
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "main.tex"
            path.write_text(source)
            self.assertEqual(c.preprocess(c.expand_source(path, {})), source)

    def test_affiliations_preserve_nested_content_and_verbatim(self):
        literal = r"\begin{verbatim}\institute{Literal}\end{verbatim}"
        source, affiliations = c.extract_affiliations(
            r"\institute{Old}\institute{\textbf{First {Institute}} \and Second\email{a@example.org}}" + literal)
        self.assertEqual(source, literal)
        self.assertEqual(affiliations,
                         "\\textsuperscript{1} \\textbf{First {Institute}}\n\n"
                         "\\textsuperscript{2} Second\\email{a@example.org}")

    def test_nested_inputs_comments_and_cycles(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            (root / "main.tex").write_text("% \\input{missing}\n\\input{section}\n25\\%")
            (root / "section.tex").write_text("content")
            tracked = {}
            self.assertIn("content\n25\\%", c.expand_source(root / "main.tex", tracked))
            self.assertEqual(len(tracked), 2)
            (root / "section.tex").write_text(r"\input{main}")
            with self.assertRaisesRegex(c.BuildError, "Circular"):
                c.expand_source(root / "main.tex", {})

    def test_missing_asset(self):
        ast = {"t": "Image", "c": [["", [], []], [], ["does-not-exist.pdf", ""]]}
        with self.assertRaisesRegex(c.BuildError, "Missing figure"):
            c.collect_assets(ast, Path.cwd(), {})

    def test_broken_reference(self):
        ast = {"meta": {}, "blocks": [c.header(c.BIB_MARK), {"t": "Para", "c": [{"t": "Link", "c": [["", [], [["reference-type", "ref"]]], [], ["#missing", ""]]}]}]}
        with self.assertRaisesRegex(c.BuildError, "Unresolved cross-reference"):
            c.transform_ast(ast, JMIR_LAYOUT)

    def test_appendix_and_bibliography_order(self):
        ast = {"meta": {}, "blocks": [c.header(c.BIB_MARK), c.header(c.APP_MARK), {"t": "Header", "c": [1, ["app:prompt", [], []], [c.string("Prompt")]]}]}
        placements = c.transform_ast(ast, JMIR_LAYOUT)
        placed = [c.text(b) for b in ast["blocks"] if b["t"] == "Div" and b["c"][0][0] in placements]
        self.assertEqual(placed, ["References", "Multimedia Appendix 1. Prompt"])
        self.assertEqual([spec["role"] for spec in placements.values()], ["references", "appendix"])

    def test_article_layout_levels_numbering_and_appendix(self):
        link = lambda label: {"t": "Link", "c": [["", [], [["reference-type", "ref"]]], [], ["#" + label, ""]]}
        starred = {"t": "Header", "c": [1, ["", ["unnumbered"], []], [c.string("Data availability")]]}
        ast = {"meta": {"title": {"t": "MetaInlines", "c": [c.string("Title")]}, "abstract": {"t": "MetaBlocks", "c": []}},
               "blocks": [{"t": "Header", "c": [1, ["sec:intro", [], []], [c.string("Introduction")]]},
                          {"t": "Header", "c": [1, ["sec:methods", [], []], [c.string("Methods")]]},
                          {"t": "Header", "c": [2, ["sec:sample", [], []], [c.string("Sample")]]},
                          starred, c.header(c.BIB_MARK), c.header(c.APP_MARK),
                          {"t": "Header", "c": [1, ["app", [], []], [c.string("Appendix")]]},
                          {"t": "Header", "c": [2, ["app:ema", [], []], [c.string("Questions")]]},
                          {"t": "Para", "c": [link("sec:sample"), link("app:ema")]}]}
        placements = c.transform_ast(ast, layout(ARTICLE))
        blocks = ast["blocks"]
        placed = [(placements[b["c"][0][0]]["role"], c.text(b)) for b in blocks if b["t"] == "Div" and b["c"][0][0] in placements]
        self.assertEqual(placed, [("title", "Title"), ("abstract", "Abstract"), ("section", "1 Introduction"), ("section", "2 Methods"),
                                  ("subsection", "2.1 Sample"), ("section", "Data availability"), ("references", "References"),
                                  ("appendix", "A Appendix"), ("subsection", "A.1 Questions")])
        self.assertNotIn("Original Paper", c.text(blocks))
        self.assertNotIn("Sample text", c.text(blocks))
        self.assertEqual(c.text(blocks[-1]), "2.1A.1")
        targets = [link["c"][2][0] for link in c.nodes(blocks[-1], "Link")]
        self.assertEqual(targets, ["#" + blocks[4]["c"][0][0], "#" + blocks[-2]["c"][0][0]])

    def test_jmir_template_layout(self):
        ast = {"meta": {"title": {"t": "MetaInlines", "c": [c.string("Title")]}},
               "blocks": [{"t": "Header", "c": [1, ["sec:intro", [], []], [c.string("Introduction")]]}, c.header(c.BIB_MARK)]}
        placements = c.transform_ast(ast, JMIR_LAYOUT)
        self.assertEqual(ast["blocks"][1]["t"], "RawBlock")
        self.assertIn("Original Paper", ast["blocks"][1]["c"][1])
        self.assertEqual(c.text(ast["blocks"][2]), "Introduction")
        self.assertEqual(placements[ast["blocks"][2]["c"][0][0]]["ppr"].find("w:pStyle", c.NS).get(c.q("val")), "Heading2")
        ref = {"t": "Para", "c": [{"t": "Link", "c": [["", [], [["reference-type", "ref"]]], [], ["#sec:intro", ""]]}]}
        ast["blocks"].insert(1, ref)
        with self.assertRaisesRegex(c.BuildError, "Unresolved cross-reference: sec:intro"):
            c.transform_ast({"meta": {}, "blocks": [{"t": "Header", "c": [1, ["sec:intro", [], []], [c.string("Intro")]]}, ref, c.header(c.BIB_MARK)]}, JMIR_LAYOUT)

    def test_list_numbering_in_heading_styles_is_switched_off(self):
        styles = c.parse(b'''<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
<w:style w:styleId="Heading1"><w:pPr><w:numPr><w:numId w:val="4"/></w:numPr></w:pPr></w:style>
<w:style w:styleId="Heading2"><w:basedOn w:val="Heading1"/></w:style><w:style w:styleId="Title"/></w:styles>''')
        self.assertEqual(c.numbered_styles(styles), {"Heading1", "Heading2"})
        ppr = c.parse(b'<w:pPr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:pStyle w:val="Heading2"/><w:keepNext/><w:jc w:val="left"/></w:pPr>')
        doc = c.parse(b'<w:body xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:bookmarkStart w:id="1" w:name="sec"/><w:p><w:pPr><w:pStyle w:val="BodyText"/></w:pPr></w:p><w:bookmarkEnd w:id="1"/></w:body>')
        c.apply_placements(doc, {"sec": {"ppr": ppr}}, {"parts": {"word/styles.xml": c.xml(styles)}})
        result = doc.find("w:p/w:pPr", c.NS)
        self.assertEqual([e.tag.split("}")[1] for e in result], ["pStyle", "keepNext", "numPr", "jc"])
        self.assertEqual(result.find("w:numPr/w:numId", c.NS).get(c.q("val")), "0")

    def test_template_placeholder_errors(self):
        for paragraphs, message in (([("Heading1", "{{chapter}}")], "Unknown template placeholder"),
                                    ([("Heading1", "{{section}}"), ("Heading1", "{{section}}")], "Duplicate"),
                                    ([("Heading1", "{{n}} {{references}}")], "may appear once"),
                                    ([("Heading1", "{{section}} {{subsection}}")], "exactly one placeholder"),
                                    ([("Heading1", "{{section}"), ("Heading1", "{{n:Z}} {{section}}")], "Malformed"),
                                    ([("Heading1", "{{section}}"), ("Title", "{{title}}")], "must come before"),
                                    ([("Normal", "No placeholders here")], "no layout placeholders")):
            with self.subTest(message=message), self.assertRaisesRegex(c.BuildError, message):
                layout(paragraphs)
        no_authors = layout([("Title", "{{title}}"), ("Heading1", "{{section}}"), ("Heading1", "{{references}}")])
        ast = {"meta": {"author": {"t": "MetaList", "c": [{"t": "MetaInlines", "c": [c.string("A")]}]}}, "blocks": [c.header(c.BIB_MARK)]}
        with self.assertRaisesRegex(c.BuildError, "template has no such placeholder"):
            c.transform_ast(ast, no_authors)
        with self.assertRaisesRegex(c.BuildError, "template has no such placeholder"):
            c.transform_ast({"meta": {}, "blocks": [c.header("Sub", 2), c.header(c.BIB_MARK)]}, no_authors)

    def test_graphics_paths(self):
        self.assertEqual(c.graphics_paths(r"\graphicspath{{old/}}\graphicspath{ {figures/}{other dir/} }"), ["figures/", "other dir/"])
        self.assertEqual(c.graphics_paths("no declaration"), [])
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            (root / "figures").mkdir()
            (root / "figures" / "plot.png").write_bytes(b"png")
            ast = {"t": "Image", "c": [["", [], []], [], ["plot.png", ""]]}
            self.assertEqual(c.collect_assets(ast, root, {}, ["figures/"])["plot.png"], (root / "figures" / "plot.png").resolve())

    def test_in_text_citation_must_have_one_key(self):
        cite = lambda mode: {"citationId": "a", "citationMode": {"t": mode}, "citationPrefix": [], "citationSuffix": [], "citationNoteNum": 0, "citationHash": 0}
        c.check_ast({"t": "Cite", "c": [[cite("AuthorInText")], []]})
        with self.assertRaisesRegex(c.BuildError, "exactly one key"):
            c.check_ast({"t": "Cite", "c": [[cite("AuthorInText"), cite("AuthorInText")], []]})

    def test_unsupported_semantic_command(self):
        with self.assertRaisesRegex(c.BuildError, "Unsupported content"):
            c.check_ast({"t": "RawInline", "c": ["latex", r"\unknown{important text}"]})


class ZoteroTests(unittest.TestCase):
    def test_group_preferred_and_personal_fallback(self):
        z = c.Zotero()
        paths = []
        def inventory(path):
            paths.append(path)
            return [record("group")] if "groups" in path else [record("personal", "PERSONAL", "users/123"), record("group", "DUPLICAT", "users/123")]
        def get(path, **params):
            key = "personal" if "PERSONAL" in path else "group"
            return [reference(key)["itemData"]]
        with patch.object(z, "inventory", side_effect=inventory), patch.object(z, "get", side_effect=get):
            result = z.resolve({"group", "personal"})
        self.assertEqual(paths, ["/api/groups/5808658", "/api/users/0"])
        self.assertIn("/groups/5808658/", result["group"]["uri"])
        self.assertIn("/users/123/", result["personal"]["uri"])

    def test_no_personal_request_when_group_complete(self):
        z = c.Zotero()
        with patch.object(z, "inventory", return_value=[record("a")]) as inv, patch.object(z, "get", return_value=[reference("a")["itemData"]]):
            z.resolve({"a"})
        self.assertEqual(inv.call_count, 1)

    def test_duplicate_exact_key_fails(self):
        z = c.Zotero()
        with patch.object(z, "inventory", return_value=[record("a"), record("a", "OTHERKEY")]):
            with self.assertRaisesRegex(c.BuildError, "Ambiguous"):
                z.resolve({"a"})

    def test_missing_key_is_not_fuzzy_matched(self):
        z = c.Zotero()
        with patch.object(z, "inventory", return_value=[record("ab")]):
            with self.assertRaisesRegex(c.BuildError, "No exact"):
                z.resolve({"a"})

    def test_connection_failure_does_not_fall_back(self):
        z = c.Zotero()
        with patch.object(z, "inventory", side_effect=c.BuildError("unavailable")) as inv:
            with self.assertRaisesRegex(c.BuildError, "unavailable"):
                z.resolve({"a"})
        self.assertEqual(inv.call_count, 1)

    def test_inventory_paginates(self):
        z = c.Zotero()
        with patch.object(z, "get", side_effect=[[record("a")] * 100, [record("b")]]) as get:
            self.assertEqual(len(z.inventory("/api/groups/5808658")), 101)
        self.assertEqual(get.call_args_list[1].kwargs["start"], 100)

    def test_request_is_get_and_disables_redirects(self):
        z = c.Zotero()
        with patch.object(z.opener, "open") as op:
            op.return_value.__enter__.return_value.read.return_value = b"[]"
            z.get("/api/groups/5808658/items/top", limit=100)
        self.assertEqual(op.call_args.args[0].get_method(), "GET")
        with self.assertRaisesRegex(c.BuildError, "redirected"):
            c.NoRedirect().redirect_request(None, None, 302, "", {}, "https://example.com")


class WordIntegrationTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        sibling = Path(sys.executable).with_name("pandoc")
        cls.pandoc = os.environ.get("PANDOC") or shutil.which("pandoc") or (str(sibling) if sibling.is_file() else None)
        cls.template = c.HERE / "templates" / "JMIR.docx"
        cls.csl = c.HERE / "styles" / "journal-of-medical-internet-research.csl"
        if not cls.pandoc or not cls.template.exists() or not cls.csl.exists():
            raise unittest.SkipTest("Set PANDOC and retain the bundled template and style for integration tests")

    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.root = Path(self.tmp.name).resolve()
        self.source = self.root / "main.tex"
        self.output = self.root / "result.docx"
        self.source.write_text(r"""\documentclass{article}
\title{Test manuscript}\author{Anonymous Authors}
\begin{document}\maketitle
\begin{abstract}Preserve this abstract.\end{abstract}
\section{Introduction}
First \cite{b}. Group \cite{a,b}. Repeat \cite{b}.
\bibliography{references}
\appendix\section{Prompt}\label{app:prompt}
\begin{verbatim}
100% literal and {braces}
second line
\end{verbatim}
\end{document}
""")
        self.args = c.argparse.Namespace(source=self.source, template=self.template, output=self.output, pandoc=self.pandoc, csl=self.csl, check=False)

    def build(self):
        with patch.object(c.Zotero, "resolve", side_effect=lambda keys: {k: reference(k) for k in keys}):
            return c.compile_document(self.args)

    def test_native_fields_reorder_group_repeat_and_new_reference(self):
        before = c.digest(self.template)
        report = self.build()
        self.assertEqual([x["text"] for x in report["citations"]], ["[1]", "[1,2]", "[1]"])
        self.assertEqual(report["validation"]["citation_fields"], 3)
        self.assertEqual(c.digest(self.template), before)
        with ZipFile(self.output) as z:
            doc = c.parse(z.read("word/document.xml"))
            visible = "".join(doc.xpath(".//w:t/text()", namespaces=c.NS))
        self.assertIn("100% literal and {braces}", visible)
        self.assertLess(visible.index("References"), visible.index("Multimedia Appendix 1."))
        self.source.write_text(self.source.read_text().replace("First \\cite{b}.", "First \\cite{a}. New \\cite{c}."))
        report = self.build()
        self.assertEqual(report["validation"]["references"], 3)
        self.assertEqual(report["citations"][-1]["text"], "[3]")

    def test_article_layout_and_in_text_citation_in_word(self):
        self.source.write_text(self.source.read_text().replace("Repeat \\cite{b}.", "As \\citet{a} showed."))
        self.args.template = layout_template(self.root / "article.docx", ARTICLE)
        report = self.build()
        self.assertEqual(report["validation"]["citation_fields"], 3)
        with ZipFile(self.output) as z:
            doc = c.parse(z.read("word/document.xml"))
        paragraphs = [(p.find("w:pPr/w:pStyle", c.NS), "".join(p.xpath(".//w:t/text()", namespaces=c.NS))) for p in doc.findall("w:body/w:p", c.NS)]
        styled = [(s.get(c.q("val")) if s is not None else None, t) for s, t in paragraphs]
        self.assertEqual(styled[0], ("Title", "Test manuscript"))
        self.assertIn(("Heading1", "1 Introduction"), styled)
        self.assertIn(("Heading1", "A Prompt"), styled)
        self.assertNotIn("Original Paper", [t for _, t in styled])
        self.assertFalse(doc.xpath(".//w:pageBreakBefore", namespaces=c.NS))
        narrative = report["citations"][-1]
        self.assertEqual(narrative["keys"], ["a"])
        sentence = next(t for _, t in styled if "showed" in t)
        self.assertIn("As Authora " + narrative["text"] + " showed.", sentence)
        fields = [json.loads(i[i.index("{"):]) for i in doc.xpath(".//w:instrText/text()", namespaces=c.NS) if "ZOTERO_ITEM" in i]
        self.assertTrue(fields[-1]["citationItems"][0]["suppress-author"])
        self.assertNotIn("suppress-author", fields[0]["citationItems"][0])

    def test_failed_build_preserves_existing_output(self):
        self.output.write_bytes(b"previous successful output")
        with patch.object(c.Zotero, "resolve", side_effect=c.BuildError("unavailable")):
            with self.assertRaises(c.BuildError):
                c.compile_document(self.args)
        self.assertEqual(self.output.read_bytes(), b"previous successful output")
        with patch.object(c.Zotero, "resolve", side_effect=lambda keys: {k: reference(k) for k in keys}), patch.object(c, "validate_docx", side_effect=c.BuildError("invalid DOCX")):
            with self.assertRaisesRegex(c.BuildError, "invalid DOCX"):
                c.compile_document(self.args)
        self.assertEqual(self.output.read_bytes(), b"previous successful output")

    def test_llncs_author_details_in_word(self):
        authors = r"""% \author{Commented Author}\institute{Commented Institute}
\author{Akshaye Shenoi\orcidID{0000-0002-7076-4255}\inst{1,2}, MSc \and
Jacqueline L. Mair\orcidID{0000-0002-1466-8680}\inst{1,2}, PhD\thanks{Corresponding \textbf{author}.}}
\authorrunning{A. Shenoi et al.}
\institute{Future Health Technologies Programme, Singapore-ETH Centre \and
Center for Digital Health Interventions, ETH Zurich}
"""
        original = self.source.read_text().replace(r"\documentclass{article}", r"\documentclass{llncs}")
        # LLNCS declarations can appear in the preamble or after begin{document}.
        for in_body in (False, True):
            with self.subTest(in_body=in_body):
                source = original.replace(r"\author{Anonymous Authors}", "" if in_body else authors)
                if in_body:
                    source = source.replace(r"\maketitle", authors + r"\maketitle")
                self.source.write_text(source)
                self.build()
                with ZipFile(self.output) as z:
                    doc = c.parse(z.read("word/document.xml"))
                    notes = c.parse(z.read("word/footnotes.xml"))
                    rels = c.parse(z.read("word/_rels/document.xml.rels"))
                paragraphs = ["".join(p.xpath(".//w:t/text()", namespaces=c.NS))
                              for p in doc.findall("w:body/w:p", c.NS)]
                # The article-type heading follows the title, before author details.
                self.assertEqual(paragraphs.pop(1), "Original Paper")
                self.assertIn("Akshaye Shenoi (ORCID: 0000-0002-7076-4255)1,2, MSc", paragraphs[1])
                self.assertIn("Jacqueline L. Mair (ORCID: 0000-0002-1466-8680)1,2, PhD", paragraphs[2])
                self.assertEqual(paragraphs[3], "1 Future Health Technologies Programme, Singapore-ETH Centre")
                self.assertEqual(paragraphs[4], "2 Center for Digital Health Interventions, ETH Zurich")
                self.assertEqual(paragraphs[5], "Abstract")
                self.assertNotIn("Commented", "".join(paragraphs))
                self.assertNotIn("A. Shenoi et al.", "".join(paragraphs))
                self.assertIn("Corresponding author.", "".join(notes.xpath(".//w:t/text()", namespaces=c.NS)))
                self.assertTrue(doc.findall(".//w:footnoteReference", c.NS))
                superscripts = doc.xpath(".//w:r[w:rPr/w:vertAlign[@w:val='superscript']]/w:t/text()", namespaces=c.NS)
                self.assertEqual(superscripts, ["1,2", "1,2", "1", "2"])
                targets = {r.get("Target") for r in rels}
                self.assertIn("https://orcid.org/0000-0002-7076-4255", targets)
                self.assertIn("https://orcid.org/0000-0002-1466-8680", targets)

    def test_check_writes_nothing(self):
        self.args.check = True
        before = sorted(p.name for p in self.root.iterdir())
        self.build()
        self.assertEqual(sorted(p.name for p in self.root.iterdir()), before)

    def test_relocated_folder_builds_with_external_source(self):
        relocated = self.root / "moved compiler"
        relocated.mkdir()
        shutil.copy2(c.HERE / "compile_word.py", relocated)
        for folder in ("templates", "styles"):
            shutil.copytree(c.HERE / folder, relocated / folder)
        module = runpy.run_path(str(relocated / "compile_word.py"))
        args = module["build_parser"]().parse_args(["--source", str(self.source), "--pandoc", self.pandoc])
        self.assertEqual(args.template, relocated / "templates" / "JMIR.docx")
        with patch.object(module["Zotero"], "resolve", side_effect=lambda keys: {k: reference(k) for k in keys}):
            report = module["compile_document"](args)
        self.assertEqual(Path(report["output"]), relocated / "output" / "main.docx")
        self.assertEqual(report["validation"]["citation_fields"], 3)
        self.assertTrue((relocated / "output" / "main.build.json").is_file())

    def test_table_layout_commands_and_verbatim_alignment(self):
        table = r"""\begin{table}
\caption{A small table}\label{tab:test}
\makebox[\textwidth][c]{\begin{tabular}{lrr}
\hline
Model & \multicolumn{2}{c}{Scores} \\
\cline{2-3}
 & First & Second \\
\hline
A & 0.71 & 0.82 \\
\hline
\end{tabular}}
\end{table}
See Table~\ref{tab:test}.
"""
        self.source.write_text(self.source.read_text().replace(r"\bibliography", table + r"\bibliography"))
        report = self.build()
        self.assertEqual(report["validation"]["tables"], 1)
        with ZipFile(self.output) as z:
            doc = c.parse(z.read("word/document.xml"))
        tbl = doc.find(".//w:tbl", c.NS)
        table_text = "".join(tbl.xpath(".//w:t/text()", namespaces=c.NS))
        self.assertNotIn("2-3", table_text)
        self.assertIn("0.71", table_text)
        self.assertEqual(len(tbl.findall("w:tr", c.NS)), 3)
        self.assertEqual(tbl.find("w:tblPr/w:tblStyle", c.NS).get(c.q("val")), "JMIRTable")
        self.assertEqual(tbl.find(".//w:r/w:rPr/w:sz", c.NS).get(c.q("val")), "16")
        code = doc.find(".//w:pPr/w:pStyle[@w:val='SourceCode']", c.NS)
        self.assertEqual(code.getparent().find("w:jc", c.NS).get(c.q("val")), "left")


if __name__ == "__main__":
    unittest.main()
