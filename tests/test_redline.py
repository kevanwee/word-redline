import json
import re
import subprocess
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
from xml.dom import minidom

SCRIPTS = Path(__file__).resolve().parents[1] / "skills" / "word-redline" / "scripts"
sys.path.insert(0, str(SCRIPTS))
import redline  # noqa: E402  constraint: the script folder is not a package

W = redline.W
CAP = "The Supplier\u2019s liability is capped at twelve (12) months of Fees."


def run(text, props="", tag="t"):
    return f'<w:r><w:rPr>{props}</w:rPr><w:{tag} xml:space="preserve">{text}</w:{tag}></w:r>'


def para(*content, style=None, mark=""):
    style = f'<w:pStyle w:val="{style}"/>' if style else ""
    return f"<w:p><w:pPr>{style}<w:rPr>{mark}</w:rPr></w:pPr>{''.join(content)}</w:p>"


def tracked(tag, content, author="Beta Counsel", number=900):
    return f'<w:{tag} w:id="{number}" w:author="{author}" w:date="2026-01-05T09:00:00Z">{content}</w:{tag}>'


def part(root, body):
    return (f'<w:{root} xmlns:w="{W}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
            f'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" mc:Ignorable="w14">{body}</w:{root}>')


def field(result):
    return ('<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> REF _Ref1 </w:instrText></w:r>'
            f'<w:r><w:fldChar w:fldCharType="separate"/></w:r>{run(result)}<w:r><w:fldChar w:fldCharType="end"/></w:r>')


BODY = [
    para(run("SYNTHETIC SERVICES AGREEMENT")),
    para(run("Liability"), style="L0"),
    para(run("The Supplier\u2019s ", "<w:b/>"), run("liability is cap"), run("ped at twelve (12) months of Fees."), style="L1"),
    para(run("Notice may be given by email."), style="L1"),
    para(run("Notice may be given by post, subject to clause "), field("7.1"), run(" and the Schedule."), style="L1"),
]


class RedlineTest(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.dir = Path(tmp.name)

    def docx(self, body, name="in.docx", extra=None):
        styles = "".join(
            f'<w:style w:type="paragraph" w:styleId="L{i}"><w:name w:val="L{i}"/><w:pPr><w:numPr><w:ilvl w:val="{i}"/>'
            f'<w:numId w:val="1"/></w:numPr></w:pPr></w:style>' for i in (0, 1))
        levels = "".join(
            f'<w:lvl w:ilvl="{i}"><w:start w:val="{start}"/><w:numFmt w:val="decimal"/><w:lvlText w:val="{text}"/></w:lvl>'
            for i, start, text in ((0, 7, "%1."), (1, 1, "%1.%2")))
        path = self.dir / name
        parts = {
            "[Content_Types].xml": '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                                   '<Default Extension="xml" ContentType="application/xml"/></Types>',
            "word/_rels/document.xml.rels":
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>',
            "word/document.xml": part("document", f"<w:body>{''.join(body)}<w:sectPr/></w:body>"),
            "word/styles.xml": part("styles", styles),
            "word/numbering.xml": part("numbering", f'<w:abstractNum w:abstractNumId="0">{levels}</w:abstractNum>'
                                       '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>'),
            **(extra or {})}
        with zipfile.ZipFile(path, "w") as z:
            for key, content in parts.items():
                z.writestr(key, content)
        return path

    def cli(self, *args, code=0):
        done = subprocess.run([sys.executable, str(SCRIPTS / "redline.py"), *map(str, args)],
                              capture_output=True, text=True, encoding="utf-8")
        self.assertEqual(done.returncode, code, done.stdout + done.stderr)
        return done.stdout + done.stderr

    def apply(self, changes, body=BODY, code=0, **kwargs):
        source = self.docx(body, **kwargs)
        listed = self.dir / "changes.json"
        listed.write_text(json.dumps(changes), encoding="utf-8")
        self.out = self.dir / "out.docx"
        return self.cli("apply", source, listed, self.out, "--author", "Alpha Counsel", code=code)

    def views(self):
        doc = redline.WordFile(self.out)
        return doc.view(lambda el: True), doc.view(lambda el: False)

    def xml(self, name="word/document.xml"):
        with zipfile.ZipFile(self.out) as z:
            return z.read(name).decode("utf-8")

    def tag_texts(self, tag):
        dom = minidom.parseString(self.xml())
        return [redline.all_text(el) for el in dom.getElementsByTagName(f"w:{tag}")
                if el.parentNode.localName != "rPr"]


class HiddenTextTests(RedlineTest):
    CASES = (
        ("hidden by direct formatting", para(run("Capped, "), run("not ", "<w:vanish/>"), run("uncapped.")), "not"),
        ("hidden by its style", para(run("Ten years."), style="Quiet"), "Ten years."),
        ("white on a white page", para(run("Ten years.", '<w:color w:val="FFFFFF"/>')), "Ten years."),
        ("black on a black highlight",
         para(run("Ten years.", '<w:color w:val="000000"/><w:highlight w:val="black"/>')), "Ten years."),
        ("one point type", para(run("Ten years.", '<w:sz w:val="2"/>')), "Ten years."),
        ("split between two runs",
         para(run("Ten ", "<w:vanish/>"), run("years.", "<w:vanish/>")), '"Ten years."'),
        ("tracked insertion", para(tracked("ins", run("Ten years.", "<w:vanish/>"))), "Ten years."),
        ("zero-width space", para(run("inde\u200bmnity")), "inde\\u200bmnity"),
        ("Cyrillic letter in a Latin word", para(run("L\u0456ability")), "L\\u0456ability"),
        ("private characters", para(run("\ue001\ue002\ue003")), "private characters"))
    VISIBLE = (
        ("vanish switched off", para(run("Plain.", '<w:vanish w:val="0"/>'))),
        ("white on a dark highlight", para(run("Plain.", '<w:color w:val="FFFFFF"/><w:highlight w:val="black"/>'))),
        ("white in a dark cell",
         '<w:tbl><w:tr><w:tc><w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="1F3864"/></w:tcPr>'
         + para(run("Plain.", '<w:color w:val="FFFFFF"/>')) + "</w:tc></w:tr></w:tbl>"),
        ("white where the table style is dark",
         '<w:tbl><w:tblPr><w:tblStyle w:val="Dark"/></w:tblPr><w:tr><w:tc>'
         + para(run("Plain.", '<w:color w:val="FFFFFF"/>')) + "</w:tc></w:tr></w:tbl>"),
        ("hidden punctuation", para(run("Plain."), run(" | ", "<w:vanish/>"))),
        ("grey but readable", para(run("Plain.", '<w:color w:val="A6A6A6"/>'))),
        ("deleted hidden text", para(tracked("del", run("Gone.", "<w:vanish/>", "delText")))),
        ("Greek word", para(run("\u03bd\u03cc\u03bc\u03bf\u03c2"))))
    STYLES = part("styles", '<w:style w:type="paragraph" w:styleId="Quiet"><w:rPr><w:vanish/></w:rPr></w:style>'
                  '<w:style w:type="table" w:styleId="Dark"><w:tblStylePr w:type="firstRow"><w:tcPr>'
                  '<w:shd w:val="clear" w:fill="000000"/></w:tcPr></w:tblStylePr></w:style>')

    def read(self, body, **extra):
        return self.cli("read", self.docx([body], extra={"word/styles.xml": self.STYLES, **extra}))

    def test_text_a_reader_cannot_see_is_reported(self):
        for name, body, quoted in self.CASES:
            with self.subTest(name):
                warned = self.read(body)
                self.assertIn("WARNING", warned)
                self.assertIn(quoted, warned)

    def test_text_a_reader_can_see_is_not_reported(self):
        for name, body in self.VISIBLE:
            with self.subTest(name):
                self.assertNotIn("WARNING", self.read(body))

    def test_hidden_text_in_a_footer_is_reported(self):
        footer = part("ftr", para(run("Ten years.", "<w:vanish/>")))
        self.assertIn("Ten years.", self.read(para(run("Plain.")), **{"word/footer1.xml": footer}))

    def test_a_font_carried_by_the_file_is_reported(self):
        fonts = part("fonts", '<w:font w:name="Odd Serif"><w:embedRegular/></w:font><w:font w:name="Arial"/>')
        warned = self.read(para(run("Plain.")), **{"word/fontTable.xml": fonts})
        self.assertIn("1 font(s): Odd Serif.", warned)

    def test_every_command_that_reads_a_file_warns(self):
        body = [para(run("Capped, "), run("not ", "<w:vanish/>"), run("uncapped."))]
        source = self.docx(body)
        self.assertIn("WARNING", self.cli("list", source))
        self.assertIn("WARNING", self.cli("compare", self.docx(body, name="sent.docx"), source))
        self.assertIn("WARNING", self.apply([{"find": "uncapped", "comment": "Why?"}], body=body))

    def test_a_long_list_says_how_many_were_left_out(self):
        body = "".join(para(run(f"Hidden {i}.", "<w:vanish/>")) for i in range(23))
        self.assertIn("3 more hidden passages", self.read(body))


class ApplyTests(RedlineTest):
    def test_an_edit_across_runs_marks_only_the_words_that_changed(self):
        self.apply([{"find": "liability is capped at twelve (12) months", "replace": "liability is capped at six (6) months",
                     "comment": "Agreed cap."}])
        self.assertEqual(self.tag_texts("del"), ["twelve (12)"])
        self.assertEqual(self.tag_texts("ins"), ["six (6)"])
        rejected, accepted = self.views()
        self.assertEqual(rejected[2], CAP)
        self.assertEqual(accepted[2], CAP.replace("twelve (12)", "six (6)"))

    def test_the_report_counts_the_changes_the_reader_will_see(self):
        text = self.apply([{"find": "The Supplier's liability is capped at twelve (12) months",
                            "replace": "The Vendor's liability is capped at six (6) months", "comment": "Agreed."}])
        self.assertIn("1 edits, which make 2 tracked changes, and 1 comments", text)

    def test_the_comment_is_anchored_registered_and_attributed(self):
        self.apply([{"find": "email", "comment": "Is email enough?"}])
        self.assertIn("Is email enough?", self.xml("word/comments.xml"))
        self.assertIn('w:author="Alpha Counsel"', self.xml("word/comments.xml"))
        self.assertIn("/word/comments.xml", self.xml("[Content_Types].xml"))
        self.assertIn("comments.xml", self.xml("word/_rels/document.xml.rels"))
        self.assertRegex(self.xml(), r"commentRangeStart.*email.*commentRangeEnd.*commentReference")
        self.assertEqual(self.tag_texts("ins") + self.tag_texts("del"), [])

    def test_a_new_comment_joins_the_comments_already_there(self):
        rels = ('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" '
                f'Type="{redline.COMMENTS_TYPE}" Target="comments.xml"/></Relationships>')
        old = part("comments", '<w:comment w:id="4" w:author="Beta Counsel">' + para(run("Theirs")) + "</w:comment>")
        self.apply([{"find": "email", "comment": "Ours"}],
                   extra={"word/comments.xml": old, "word/_rels/document.xml.rels": rels})
        self.assertRegex(self.xml("word/comments.xml"), r'w:id="4".*Theirs.*w:id="5".*Ours')

    def test_the_inserted_words_keep_the_formatting_of_the_words_they_replace(self):
        self.apply([{"find": "The Supplier's liability", "replace": "The Vendor's liability"}])
        self.assertRegex(self.xml(), r"<w:ins [^>]*><w:r><w:rPr><w:b/></w:rPr><w:t[^>]*>Vendor\u2019s</w:t>")

    def test_text_that_appears_twice_is_refused_until_the_paragraph_is_named(self):
        change = {"find": "Notice may be given", "replace": "Notice must be given"}
        self.assertIn("appears 2 times", self.apply([change], code=1))
        self.assertFalse(self.out.exists())
        self.apply([{**change, "paragraph": 4}])
        self.assertEqual(self.views()[1][3], "Notice must be given by email.")

    def test_one_change_that_cannot_be_placed_stops_the_whole_file(self):
        message = self.apply([{"find": "email", "replace": "courier"}, {"find": "no such words", "replace": "x"}], code=1)
        self.assertIn("change 2", message)
        self.assertIn("not found", message)
        self.assertFalse(self.out.exists())

    def test_overlapping_changes_are_refused(self):
        self.assertIn("overlaps", self.apply([{"find": "twelve (12)", "replace": "six (6)"},
                                              {"find": "(12) months", "replace": "(12) weeks"},
                                              {"find": "at twelve (12) months of", "comment": "x"}], code=1))

    def test_a_missing_clause_without_a_place_is_refused(self):
        message = self.apply([{"find": None, "replace": "New clause.", "insert_if_missing": True}], code=1)
        self.assertIn("insert_after", message)

    def test_new_paragraphs_follow_the_anchor_and_vanish_on_reject(self):
        self.apply([{"insert_after": 4, "paragraphs": [{"text": "Audit", "like": 2}, {"text": "The Client may audit.", "like": 4}],
                     "comment": "New right."}])
        rejected, accepted = self.views()
        self.assertEqual(accepted[4:6], ["Audit", "The Client may audit."])
        self.assertEqual(len(rejected), len(BODY))
        labels = [p.label for p in redline.WordFile(self.out).paragraphs]
        self.assertEqual(labels[4:6], ["8", "8.1"])

    def test_a_run_in_heading_takes_the_heading_format_of_the_clause_it_follows(self):
        self.apply([{"insert_after": 3, "paragraphs": [{"heading": "Audit.", "text": "The Client may audit."}]}])
        self.assertRegex(self.xml(), r"<w:b/></w:rPr><w:t[^>]*>Audit\. </w:t></w:r><w:r><w:rPr/><w:t[^>]*>The Client may audit")

    def test_a_paragraph_added_at_the_end_vanishes_on_reject(self):
        self.apply([{"insert_after": 5, "paragraphs": [{"text": "Last words.", "like": 1}]}])
        rejected, accepted = self.views()
        self.assertEqual(accepted[-1], "Last words.")
        self.assertEqual(len(rejected), len(BODY))
        self.assertIn("pPrChange", self.xml())

    def test_deleting_all_the_text_of_a_paragraph_removes_the_paragraph(self):
        self.apply([{"find": "Notice may be given by email.", "replace": ""}])
        self.assertEqual(len(self.views()[1]), len(BODY) - 1)
        self.assertEqual(len(self.views()[0]), len(BODY))

    def test_part_of_a_cross_reference_is_refused(self):
        self.assertIn("cross-reference", self.apply([{"find": "subject to clause 7", "replace": "subject to clause 8"}], code=1))

    def test_a_whole_cross_reference_is_deleted_with_its_field_codes(self):
        self.apply([{"find": "clause 7.1 and", "replace": "clause 7.2 and"}])
        self.assertEqual(self.xml().count("fldCharType"), 3)
        self.assertIn("delInstrText", self.xml())
        self.assertRegex(self.xml(), r"<w:del [^>]*><w:r><w:fldChar")
        self.assertIn("clause 7.2 and the Schedule", self.views()[1][4])

    def test_our_edit_inside_their_insertion_keeps_their_name_on_it(self):
        body = [para(run("Fees are due "), tracked("ins", run("within ninety days of receipt")), run("."))]
        self.apply([{"find": "ninety", "replace": "thirty", "comment": "Our standard."}], body=body)
        ours, theirs = [], []
        for change in redline.WordFile(self.out).changes():
            (ours if change.author == "Alpha Counsel" else theirs).append(change)
        self.assertTrue(ours and theirs)
        self.assertEqual(self.views(), (["Fees are due ."], ["Fees are due within thirty days of receipt."]))
        ids = re.findall(r'<w:(?:ins|del) w:id="(\d+)"', self.xml())
        self.assertEqual(len(ids), len(set(ids)))

    def test_the_source_and_an_existing_file_are_never_overwritten(self):
        source = self.docx(BODY)
        before = source.read_bytes()
        listed = self.dir / "c.json"
        listed.write_text('[{"find": "email", "replace": "courier"}]', encoding="utf-8")
        self.assertIn("already exists", self.cli("apply", source, listed, source, "--author", "A", code=1))
        self.assertEqual(source.read_bytes(), before)

    def test_a_footnote_in_the_deleted_words_is_refused(self):
        body = [para(run("Fees are "), '<w:r><w:footnoteReference w:id="2"/></w:r>', run("due now."))]
        self.assertIn("footnote", self.apply([{"find": "Fees are due now", "replace": "Nothing owed"}], body=body, code=1))


THEIRS = [
    para(run("Liability"), style="L0"),
    para(run("Capped at "), tracked("del", run("twelve", tag="delText")), tracked("ins", run("three"), number=901),
         run(" months."), style="L1"),
    para(tracked("ins", run("Beta may assign."), number=902), style="L1", mark=tracked("ins", "", number=903)),
    para(run("Fees", "<w:b/>" + tracked("rPrChange", "<w:rPr/>", number=904)), run(" are due."), style="L1"),
]
FOOTNOTES = part("footnotes", '<w:footnote w:id="2">' + para(run("Net"), tracked("ins", run(" of tax"), number=905)) + "</w:footnote>")


class ReadTests(RedlineTest):
    def test_read_shows_the_number_word_displays_and_the_accepted_text(self):
        text = self.cli("read", self.docx(THEIRS))
        self.assertIn("P2 | 7.1 | Capped at three months.", text)

    def test_a_deleted_clause_does_not_push_up_the_numbers_after_it(self):
        gone = para(tracked("del", run("Old", tag="delText")), style="L1", mark=tracked("del", "", number=901))
        doc = redline.WordFile(self.docx([para(run("Liability"), style="L0"), gone, para(run("Cap"), style="L1")]))
        self.assertEqual([p.label for p in doc.paragraphs], ["7", "7.1", "7.1"])

    def test_every_tracked_element_is_listed_including_footnotes_and_formatting(self):
        path = self.docx(THEIRS, extra={"word/footnotes.xml": FOOTNOTES})
        text = self.cli("list", path)
        self.assertIn("4 changes", text)
        self.assertIn("6 tracked elements", text)
        self.assertIn("Capped at [-twelve-]{+three+} months.", text)
        self.assertIn("7.1", text)
        self.assertIn("footnotes", text)
        self.assertRegex(text, r"formatting[\s\S]*b on \u201cFees")

    def test_comments_are_listed_apart_from_changes(self):
        body = [para('<w:commentRangeStart w:id="4"/>', run("Fees"), '<w:commentRangeEnd w:id="4"/>', run(" are due."))]
        comments = part("comments", '<w:comment w:id="4" w:author="Beta Counsel">' + para(run("Minor tidy-up")) + "</w:comment>")
        text = self.cli("list", self.docx(body, extra={"word/comments.xml": comments}))
        self.assertIn("0 changes", text)
        self.assertRegex(text, r"K1 .*Beta Counsel[\s\S]*Fees[\s\S]*Minor tidy-up")

    def test_a_deleted_table_row_is_one_change(self):
        cell = "<w:tc>" + para(tracked("del", run("Old fee", tag="delText"), number=911), mark=tracked("del", "", number=912)) + "</w:tc>"
        table = "<w:tbl><w:tr><w:trPr>" + tracked("del", "", number=910) + f"</w:trPr>{cell}{cell}</w:tr></w:tbl>"
        text = self.cli("list", self.docx([table, para(run("End"))]))
        self.assertIn("1 changes, made up of 5 tracked elements", text)
        self.assertRegex(text, r"table row deleted[\s\S]*Old fee")

    def test_a_file_that_does_not_track_formatting_says_so(self):
        settings = part("settings", "<w:doNotTrackFormatting/>")
        self.assertIn("set not to track formatting", self.cli("list", self.docx(THEIRS, extra={"word/settings.xml": settings})))

    def account(self, groups, code):
        listed = self.dir / "groups.json"
        listed.write_text(json.dumps(groups), encoding="utf-8")
        return self.cli("account", self.docx(THEIRS, extra={"word/footnotes.xml": FOOTNOTES}), listed, code=code)

    def test_the_sum_passes_only_when_every_change_is_placed_once(self):
        cap = {"title": "Cap", "changes": ["C1"]}
        good = self.account({"positions": [cap, {"title": "Assignment", "changes": ["C2"]}], "cosmetic": ["C3", "C4"]}, 0)
        self.assertIn("4 changes: 2 in 2 positions, 2 cosmetic, 0 unaccounted", good)
        self.assertRegex(good, r"look again[\s\S]*C4")
        self.assertRegex(self.account({"positions": [cap], "cosmetic": ["C3", "C4"]}, 1), r"1 unaccounted[\s\S]*C2")
        self.assertIn("more than once: C1", self.account({"positions": [cap, cap], "cosmetic": ["C2", "C3", "C4"]}, 1))
        self.assertIn("no such change: C9", self.account({"positions": [cap], "cosmetic": ["C2", "C3", "C4", "C9"]}, 1))

    def test_a_change_made_without_tracking_is_found(self):
        sent = self.docx([para(run("Capped at twelve months.")), para(run("Fees are due."))], name="sent.docx")
        honest = [para(run("Capped at "), tracked("del", run("twelve", tag="delText")), tracked("ins", run("three")), run(" months."))]
        clean = self.docx([*honest, para(run("Fees are due."))], name="clean.docx")
        self.assertIn("No untracked changes", self.cli("compare", sent, clean))
        silent = self.docx([*honest, para(run("Fees are not due."))], name="silent.docx")
        self.assertIn("Fees are {+not +}due.", self.cli("compare", sent, silent, code=1))

    def test_silent_changes_in_notes_and_formatting_are_found(self):
        def notes(text):
            return {"word/footnotes.xml": part("footnotes", '<w:footnote w:id="2">' + para(run(text)) + "</w:footnote>")}

        sent = self.docx([para(run("Fees are due."))], name="sent.docx", extra=notes("Net of tax"))
        note = self.docx([para(run("Fees are due."))], name="note.docx", extra=notes("Net of all tax"))
        self.assertRegex(self.cli("compare", sent, note, code=1), r"footnotes[\s\S]*Net of \{\+all \+\}tax")
        bold = self.docx([para(run("Fees", "<w:b/>"), run(" are due."))], name="bold.docx", extra=notes("Net of tax"))
        self.assertRegex(self.cli("compare", sent, bold, code=1), r"formatting[\s\S]*Fees")

    def test_it_runs_in_isolated_mode(self):
        done = subprocess.run([sys.executable, "-I", str(SCRIPTS / "redline.py"), "read", str(self.docx(BODY))],
                              capture_output=True, check=False)
        self.assertEqual(done.returncode, 0, done.stderr)

    def test_our_own_earlier_changes_are_not_reported_as_theirs(self):
        ours = para(run("Fees are due"), tracked("ins", run(" monthly"), author="Alpha Counsel"), run("."))
        sent = self.docx([ours], name="sent.docx")
        self.assertIn("No untracked changes", self.cli("compare", sent, self.docx([ours], name="back.docx")))

    def test_a_new_change_by_someone_who_also_edited_the_sent_file_is_still_theirs(self):
        first = tracked("ins", run(" monthly"))
        later = tracked("ins", run(" in advance"), number=901).replace("2026-01-05", "2026-02-09")
        sent = self.docx([para(run("Fees are due"), first, run("."))], name="sent.docx")
        back = self.docx([para(run("Fees are due"), first, later, run("."))], name="back.docx")
        self.assertIn("No untracked changes", self.cli("compare", sent, back))


if __name__ == "__main__":
    unittest.main()
