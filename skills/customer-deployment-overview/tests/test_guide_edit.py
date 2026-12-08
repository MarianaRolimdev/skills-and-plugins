"""Tests for scripts/guide_edit.py and scripts/replace-guide-safely.ps1 (temporary files only)."""
import hashlib
import io
import json
import os
import subprocess
import sys
import tempfile
import unittest
import xml.etree.ElementTree as ET
import zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
SCRIPTS = os.path.join(os.path.dirname(HERE), "scripts")
sys.path.insert(0, SCRIPTS)
import guide_edit as G  # noqa: E402

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
DOC = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<w:document xmlns:w="%s" xmlns:r="%s"><w:body>'
    '<w:p w14:x="1" xmlns:w14="urn:x"><w:r><w:t>Intro</w:t></w:r></w:p>'
    '<w:tbl><w:tblPr/><w:tr><w:tc><w:p><w:pPr><w:spacing w:after="120"/></w:pPr><w:r><w:rPr><w:lang w:val="en-US"/></w:rPr><w:t>Old</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'
    '<w:p w:rsidR="1"/>'
    '<w:p><w:r><w:t>After</w:t></w:r></w:p>'
    '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>'
    '</w:body></w:document>'
) % (W, R)
RELS = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId5" Type="%s" Target="https://example.org/a" TargetMode="External"/></Relationships>') % G.REL_TYPE


def make_docx(path):
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>')
        z.writestr("word/document.xml", DOC)
        z.writestr("word/_rels/document.xml.rels", RELS)


def write_bytes(path, data):
    with open(path, "wb") as f:
        f.write(data)


def read_bytes(path):
    with open(path, "rb") as f:
        return f.read()


def configured_links(doc):
    return G.Links(
        doc.parts["word/_rels/document.xml.rels"].decode("utf-8"),
        work_item_url_template="https://dev.azure.com/example/_workitems/edit/{number}",
        pull_request_url_template="https://github.com/{repository}/pull/{number}",
    )


class GuideEditTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp(prefix="guide-edit-")
        self.docx = os.path.join(self.tmp, "g.docx")
        make_docx(self.docx)
        G.set_repos({"c": "example/Customer-Repo"})

    def test_scan_and_byte_preserving_replace(self):
        d = G.GuideDoc(self.docx)
        self.assertEqual([c["tag"] for c in d.children], ["p", "tbl", "p", "p", "sectPr"])
        # a self-closing child must not swallow its neighbour
        self.assertEqual(d.text(2), '<w:p w:rsidR="1"/>')
        self.assertIn("After", d.text(3))
        new = d.replace({1: "<w:p><w:r><w:t>New</w:t></w:r></w:p>"})
        # everything outside child 1 is byte-identical
        c = d.children[1]
        self.assertEqual(new[:c["start"]], d.xml[:c["start"]])
        self.assertTrue(new.endswith(d.xml[c["end"]:]))
        ET.fromstring(new)
        self.assertNotIn(b"Old", new)

    def test_remove_child_and_list_replacement(self):
        d = G.GuideDoc(self.docx)
        new = d.replace({2: "", 1: ["<w:p/>", "<w:p/>"]})
        ET.fromstring(new)
        self.assertEqual(new.count(b"<w:p/>"), 2)
        self.assertIn(b"After", new)           # the paragraph after the removed self-closing one survives
        self.assertNotIn(b'rsidR="1"', new)

    def test_deployment_table_is_valid_and_links_are_unique(self):
        d = G.GuideDoc(self.docx)
        links = configured_links(d)
        headers = ["Pull Request", "Title", "Status", "Author", "Work item", "Solution(s) affected"]
        rows = [["{prl:c:5:develop}", "A & B <x>", "Merged on 01/01/2026", "Name", "PBI: {wi:123}; Feedback: {wi:456}\nline2", "Sol"],
                 ["{pr:c:6}", "T", "Still open", "N", "{wi:123}", "{url:https://example.org/a}"]]
        tbl = G.deployment_table(headers, [1500, 1800, 1300, 1200, 1650, 1822], rows, links)
        xml = new = d.replace({1: tbl})
        root = ET.fromstring(xml)
        ns = {"w": W}
        trs = root.findall(".//w:tbl/w:tr", ns)
        self.assertEqual(len(trs), 3)
        self.assertTrue(all(len(tr.findall("w:tc", ns)) == 6 for tr in trs))
        self.assertIsNotNone(trs[0].find("w:trPr/w:tblHeader", ns))
        self.assertIsNotNone(trs[1].find("w:trPr/w:cantSplit", ns))
        self.assertIn("A &amp; B &lt;x&gt;", tbl)
        self.assertIn("<w:br/>", tbl)
        self.assertIn("\u2192 develop", tbl)
        rels = links.finish()
        ET.fromstring(rels)
        # existing URL reused (rId5); each new URL gets one unique id >= 900
        self.assertIn('Target="https://github.com/example/Customer-Repo/pull/5"', rels)
        ids = [m for m in __import__("re").findall(r'Id="(rId\d+)"', rels)]
        self.assertEqual(len(ids), len(set(ids)))
        self.assertIn("rId5", tbl)
        self.assertEqual(sum(1 for i in ids if int(i[3:]) >= 900), len(links.new))

    def test_rewrite_paragraph_keeps_ppr_and_rpr(self):
        d = G.GuideDoc(self.docx)
        links = configured_links(d)
        t = d.text(1)
        rs = G.rows(t)
        p = t[rs[0][0]:rs[0][1]]
        pr = G.paras(p[G.cells(p)[0][0]:G.cells(p)[0][1]])
        tc = p[G.cells(p)[0][0]:G.cells(p)[0][1]]
        para = tc[pr[0][0]:pr[0][1]]
        out = G.rewrite_paragraph(para, "Filled {wi:9}", links)
        ET.fromstring('<w:r xmlns:w="%s" xmlns:r="%s">%s</w:r>' % (W, R, out))
        self.assertIn('<w:spacing w:after="120"/>', out)
        self.assertIn('<w:lang w:val="en-US"/>', out)
        self.assertEqual(G.para_text(out), "Filled 9")

    def test_links_require_explicit_configuration_and_target_branch(self):
        d = G.GuideDoc(self.docx)
        links = G.Links(d.parts["word/_rels/document.xml.rels"].decode("utf-8"))
        for token in ("{wi:123}", "{pr:c:5}"):
            with self.subTest(token=token), self.assertRaisesRegex(ValueError, "must be configured"):
                G.runs_from_markup(token, links)
        self.assertEqual(links.new, [])
        with self.assertRaisesRegex(ValueError, "verified target branch"):
            G.runs_from_markup("{prl:c:5}", configured_links(d))

    def test_link_templates_reject_unsafe_or_incomplete_urls(self):
        invalid = (
            "http://example.org/{number}",
            "https://user:password@example.org/{number}",
            "https://example.org/{number}?mode=view",
            "https://example.org/no-number",
        )
        for template in invalid:
            with self.subTest(template=template), self.assertRaises(ValueError):
                G.configured_url(template, number="123")
        with self.assertRaisesRegex(ValueError, "positive integers"):
            G.configured_url("https://example.org/{number}", number="../bad")

    def test_replace_t_fails_closed(self):
        with self.assertRaises(AssertionError):
            G.replace_t("<w:t>abc</w:t>", "missing", "x")
        self.assertEqual(G.replace_t("<w:t>a &amp; b</w:t>", "a & b", "c < d"), "<w:t>c &lt; d</w:t>")


@unittest.skipUnless(os.name == "nt", "PowerShell 5.1 helper test is Windows-only")
class ReplaceGuideSafelyTests(unittest.TestCase):
    def run_ps(self, *args):
        cmd = ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", os.path.join(SCRIPTS, "replace-guide-safely.ps1")] + list(args)
        return subprocess.run(cmd, capture_output=True, text=True)

    def setUp(self):
        self.root = tempfile.mkdtemp(prefix="replace-guide-")
        self.tmp = os.path.join(self.root, "guide")
        os.mkdir(self.tmp)
        self.target = os.path.join(self.tmp, "Guide (1).docx")
        self.new = os.path.join(self.tmp, "new.docx")
        self.backup = os.path.join(self.root, "bk", "backup.docx")
        write_bytes(self.target, b"original-bytes")
        write_bytes(self.new, b"new-bytes")
        self.h = hashlib.sha256(b"original-bytes").hexdigest().upper()

    def test_requires_confirmation_and_matching_hash(self):
        r = self.run_ps("-Target", self.target, "-NewFile", self.new, "-ExpectedHash", self.h, "-BackupPath", self.backup)
        self.assertNotEqual(r.returncode, 0)
        r = self.run_ps("-Target", self.target, "-NewFile", self.new, "-ExpectedHash", "0" * 64, "-BackupPath", self.backup, "-ConfirmedClosed")
        self.assertNotEqual(r.returncode, 0)
        self.assertEqual(read_bytes(self.target), b"original-bytes")

    def test_refuses_when_word_owner_file_exists(self):
        write_bytes(os.path.join(self.tmp, "~$ide (1).docx"), b"owner")
        r = self.run_ps("-Target", self.target, "-NewFile", self.new, "-ExpectedHash", self.h, "-BackupPath", self.backup, "-ConfirmedClosed")
        self.assertNotEqual(r.returncode, 0)
        self.assertEqual(read_bytes(self.target), b"original-bytes")

    def test_refuses_existing_backup_without_overwriting(self):
        os.makedirs(os.path.dirname(self.backup))
        write_bytes(self.backup, b"existing-backup")
        r = self.run_ps("-Target", self.target, "-NewFile", self.new, "-ExpectedHash", self.h, "-BackupPath", self.backup, "-ConfirmedClosed")
        self.assertNotEqual(r.returncode, 0)
        self.assertIn("already exists", r.stderr)
        self.assertEqual(read_bytes(self.target), b"original-bytes")
        self.assertEqual(read_bytes(self.backup), b"existing-backup")
        self.assertEqual([f for f in os.listdir(self.tmp) if f.startswith(".guide_stage_")], [])

    def test_refuses_backup_inside_guide_directory(self):
        inside = os.path.join(self.tmp, "nested", "backup.docx")
        r = self.run_ps("-Target", self.target, "-NewFile", self.new, "-ExpectedHash", self.h, "-BackupPath", inside, "-ConfirmedClosed")
        self.assertNotEqual(r.returncode, 0)
        self.assertIn("outside the guide directory", r.stderr)
        self.assertEqual(read_bytes(self.target), b"original-bytes")
        self.assertFalse(os.path.exists(inside))

    def test_replaces_with_backup(self):
        r = self.run_ps("-Target", self.target, "-NewFile", self.new, "-ExpectedHash", self.h, "-BackupPath", self.backup, "-ConfirmedClosed")
        self.assertEqual(r.returncode, 0, r.stderr)
        self.assertEqual(read_bytes(self.target), b"new-bytes")
        self.assertEqual(read_bytes(self.backup), b"original-bytes")
        self.assertEqual(json.loads(r.stdout)["previousHash"], self.h)
        self.assertEqual([f for f in os.listdir(self.tmp) if f.startswith(".guide_stage_")], [])


@unittest.skipUnless(os.name == "nt", "PowerShell syntax check is Windows-only")
class PowerShellSyntaxTests(unittest.TestCase):
    def test_scripts_parse(self):
        for name in ("replace-guide-safely.ps1", "word-refresh-toc-render.ps1",
                     "deployment-overview.ps1", "merge-customer-guide.ps1"):
            path = os.path.join(SCRIPTS, name)
            cmd = ["powershell", "-NoProfile", "-Command",
                   "$e=$null;$t=$null;[void][System.Management.Automation.Language.Parser]::ParseFile('%s',[ref]$t,[ref]$e);if($e.Count){$e|%%{$_.Message};exit 1}" % path.replace("'", "''")]
            r = subprocess.run(cmd, capture_output=True, text=True)
            self.assertEqual(r.returncode, 0, name + ": " + r.stdout + r.stderr)

    def test_refresh_never_force_stops_word_processes(self):
        path = os.path.join(SCRIPTS, "word-refresh-toc-render.ps1")
        with open(path, encoding="utf-8") as f:
            script = f.read()
        self.assertNotIn("Stop-Process", script)
        self.assertNotIn("taskkill", script.lower())
        self.assertIn("Word isolation is uncertain", script)
        self.assertIn("[IO.FileMode]::CreateNew", script)

    def test_word_helpers_refuse_existing_word_processes(self):
        for name in ("word-refresh-toc-render.ps1", "deployment-overview.ps1", "merge-customer-guide.ps1"):
            with self.subTest(script=name):
                with open(os.path.join(SCRIPTS, name), encoding="utf-8") as f:
                    script = f.read()
                self.assertIn("GetProcessesByName('WINWORD')", script)
                self.assertIn("Word is already running", script)
                self.assertNotIn("Stop-Process", script)

    def test_refresh_refuses_existing_outputs_before_opening_word(self):
        script = os.path.join(SCRIPTS, "word-refresh-toc-render.ps1")
        with tempfile.TemporaryDirectory(prefix="refresh-guards-") as root:
            source = os.path.join(root, "input.docx")
            output = os.path.join(root, "output.docx")
            log = os.path.join(root, "render.log")
            write_bytes(source, b"source")
            write_bytes(output, b"existing output")
            cmd = ["powershell", "-NoProfile", "-File", script, "-InDoc", source, "-OutDoc", output, "-Log", log]
            result = subprocess.run(cmd, capture_output=True, text=True)
            self.assertNotEqual(result.returncode, 0)
            self.assertIn("OutDoc already exists", result.stderr)
            self.assertEqual(read_bytes(output), b"existing output")
            self.assertFalse(os.path.exists(log))


if __name__ == "__main__":
    unittest.main(verbosity=2)
