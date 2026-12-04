"""Régressions sur le document fourni et petits cas XML pour les règles absentes."""

from html.parser import HTMLParser
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from convertisseur import STYLE, ErreurConversion, convertir
from sorties import apercu_html, enregistrer
from wordml import W, R

EXAMPLES = Path(__file__).resolve().parents[1] / "exemples"
ROOM = EXAMPLES / "Réservation de salle.docx"
EXPECTED = EXAMPLES / "Réservation de salle - HTML.html"


class Tree(HTMLParser):
    """Parse le fragment en vérifiant explicitement l’équilibre des balises."""
    def __init__(self, html):
        super().__init__()
        self.root = ET.Element("root")
        self.stack = [self.root]
        self.feed(html)
        self.close()
        if self.stack != [self.root]:
            raise AssertionError("Balise encore ouverte")

    def handle_starttag(self, tag, attrs):
        node = ET.SubElement(self.stack[-1], tag, dict(attrs))
        if tag not in {"hr", "br", "img", "col", "meta"}:
            self.stack.append(node)

    def handle_endtag(self, tag):
        assert self.stack.pop().tag == tag, tag

    def handle_data(self, data):
        node = self.stack[-1]
        if len(node):
            node[-1].tail = (node[-1].tail or "") + data
        else:
            node.text = (node.text or "") + data


def words(node):
    return "".join(node.itertext()).strip()


def run(text):
    return f"<w:r><w:t>{text}</w:t></w:r>"


def para(text, style="", properties=""):
    pstyle = f'<w:pStyle w:val="{style}"/>' if style else ""
    return f"<w:p><w:pPr>{pstyle}{properties}</w:pPr>{run(text)}</w:p>"


def num(level, id_=8):
    return f'<w:numPr><w:ilvl w:val="{level}"/><w:numId w:val="{id_}"/></w:numPr>'


def code_from_docx(path):
    with ZipFile(path) as z:
        doc = ET.fromstring(z.read("word/document.xml"))
        return "\n".join("".join(n.text or "" for n in p.iter(W + "t")) for p in doc.iter(W + "p"))


class Reservation(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.result = convertir(ROOM)
        cls.tree = Tree(cls.result.html).root

    def test_fragment_et_exemple_livre(self):
        self.assertTrue(self.result.html.startswith(STYLE))
        self.assertEqual(self.result.html, EXPECTED.read_text(encoding="utf-8"))
        self.assertEqual((self.result.tiroirs, self.result.tableaux, self.result.images), (2, 1, 0))
        self.assertEqual(self.result.avertissements, ())

    def test_hierarchie_et_contenu(self):
        nodes = self.tree.findall("details")
        self.assertEqual([words(n.find("summary")) for n in nodes], ["Avant la réservation", "Confirmer le créneau"])
        self.assertEqual(words(self.tree.find("h2")), "Réserver une salle de réunion")
        self.assertIn("Consultez la capacité", words(nodes[0].find("div/div/p")))
        self.assertIsNotNone(self.tree.find("p/br"))
        self.assertIsNotNone(nodes[1].find("div/ul/li/ul/li/ul/li"))
        self.assertEqual(len(nodes[1].findall("div/ul/li")), 2)
        self.assertEqual(len(nodes[1].findall(".//li")), 4)

    def test_tableau(self):
        rows = self.tree.findall("details/div/table/tr")
        self.assertEqual([[words(td) for td in tr] for tr in rows],
                         [["Salle", "Capacité"], ["Aurore", "6 personnes"], ["Jardin", "12 personnes"]])
        self.assertIn("#DDECE7", rows[0][0].get("style"))
        self.assertIn("0.5pt solid #96ABA6", rows[1][0].get("style"))
        self.assertIn("235.15pt", rows[2][1].get("style"))
        self.assertIsNotNone(rows[0][1].find("p/strong"))
        self.assertIsNone(rows[1][0].find("p/strong"))

    def test_correction_horaire(self):
        self.assertEqual(self.tree.find(".//s").text, "9 h")
        self.assertEqual(self.tree.find('.//span[@style="color: #BA3324;"]').text, " 9 h 30")
        self.assertIn("</span>.</p>", self.result.html)

    def test_exports_identiques(self):
        with TemporaryDirectory() as temp:
            for ext in ("html", "txt", "docx"):
                path = Path(temp) / ("résultat." + ext)
                enregistrer(path, self.result.html, ROOM)
                saved = code_from_docx(path) if ext == "docx" else path.read_text(encoding="utf-8")
                self.assertEqual(saved, self.result.html)


class CasComplementaires(unittest.TestCase):
    def setUp(self):
        self.temp = TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.path = Path(self.temp.name) / "cas.docx"

    def make(self, body, *, rels="", numbering=""):
        with ZipFile(self.path, "w") as f:
            f.writestr("word/document.xml", f'<w:document xmlns:w="{W[1:-1]}" xmlns:r="{R[1:-1]}" '
                       f'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><w:body>{body}</w:body></w:document>')
            if rels:
                f.writestr("word/_rels/document.xml.rels", f'<Relationships>{rels}</Relationships>')
            if numbering:
                f.writestr("word/numbering.xml", f'<w:numbering xmlns:w="{W[1:-1]}">{numbering}</w:numbering>')
        return convertir(self.path)

    def test_tiroirs_fermeture_et_retrait(self):
        body = "".join(para(t, s) for t, s in [("Un", "TitreN1"), ("Deux", "TitreN2"), ("Trois", "TitreN3"),
                        ("Masquer", "FinTiroir"), ("Suite du deux", ""), ("Fermer", "FinTiroir"),
                        ("Suite du un", ""), ("Autre", "TitreN1"), ("Fin", "FinTiroir"), ("Extérieur", "")])
        result = self.make(body)
        tree = Tree(result.html).root
        n2 = tree.find("details/div/details")
        n3 = n2.find("div/details")
        self.assertEqual(n2.get("style"), "margin-left: 40px;")
        self.assertEqual(n3.get("style"), "margin-left: 40px;")
        self.assertEqual(words(n2.find("div/p")), "Suite du deux")
        self.assertEqual(words(tree.find("details/div/p")), "Suite du un")
        self.assertEqual(words(tree.find("p")), "Extérieur")
        self.assertNotIn("Masquer", result.html)
        self.assertEqual(len(tree.findall("details")), 2)
        self.assertEqual(Tree(self.make(para("Seul", "TitreN3")).html).root.find("details").get("style"),
                         "margin-left: 80px;")

    def test_composantes_et_liste_associee(self):
        for style, signature in [("Attention", "255, 227, 135"), ("Sécurité", "253, 216, 216"),
                                 ("Informations", "#e6e7e8"), ("RéférenceDAG", "169, 208, 142"),
                                 ("ModeAutonome", "213, 228, 230")]:
            with self.subTest(style=style):
                result = self.make(para("A", style) + para("B", style) + para("C", "Paragraphedeliste")
                                   + para("Fin") + para("Invisible", "Ligne"))
                root = Tree(result.html).root
                self.assertEqual(len(root.findall("div")), 1)
                box = root.find("div")
                self.assertIn(signature, box.get("style"))
                self.assertEqual([words(p) for p in box.findall(".//p")], ["A", "B"])
                self.assertEqual(words(box.find(".//li")), "C")
                self.assertEqual(words(root.find("p")), "Fin")
                self.assertIsNotNone(root.find("hr"))
                if style in {"Attention", "Sécurité", "ModeAutonome"}:
                    self.assertIn("/icons/svg/alertes_rempli_", box.find("img").get("src"))

    def test_etapes_manuelles_et_information(self):
        root = Tree(self.make(para("1. Étape", "Paragraphedeliste") + para("1.1 Sous-étape", "Paragraphedeliste")
                              + para("Conseil", "Informations")).html).root
        self.assertEqual(len(root.findall("p")), 2)
        self.assertIn("40px", root.findall("p")[1].get("style"))
        self.assertIn("margin-left: 80px", root.find("div").get("style"))

    def test_numerotation_et_reprise(self):
        spec = ('<w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/></w:lvl>'
                '<w:lvl w:ilvl="1"><w:numFmt w:val="lowerLetter"/></w:lvl></w:abstractNum>'
                '<w:num w:numId="8"><w:abstractNumId w:val="1"/>'
                '<w:lvlOverride w:ilvl="0"><w:startOverride w:val="4"/></w:lvlOverride></w:num>')
        body = para("A", properties=num(0)) + para("a", properties=num(1)) + para("B", properties=num(0))
        body += para("Interruption") + para("C", properties=num(0))
        root = Tree(self.make(body, numbering=spec).html).root
        self.assertEqual([n.get("start") for n in root.findall("ol")], ["4", "6"])
        self.assertEqual(root.find("ol/li/ol").get("type"), "a")
        self.assertEqual([words(n) for n in root.findall("ol/li/ol/li")], ["a"])

    def test_niveaux_par_retraits(self):
        body = "".join(para(t, "Paragraphedeliste", f'<w:ind w:left="{n}"/>')
                       for t, n in [("A", 360), ("B", 720), ("C", 1080), ("D", 360)])
        root = Tree(self.make(body).html).root
        self.assertEqual(words(root.find("ul/li/ul/li/ul/li")), "C")
        self.assertEqual(len(root.findall("ul/li")), 2)

    def test_images_et_confidentialite(self):
        pic = '<w:r><w:drawing><a:blip r:embed="photo1"/></w:drawing></w:r>'
        body = "<w:p>" + run("Avant") + pic + run("Après") + "</w:p>" + para("Plan de salle", "Image")
        body += "<w:p>" + pic + "</w:p>"
        result = self.make(body, rels='<Relationship Id="photo1" Target="media/photo-interne.png"/>')
        root = Tree(result.html).root
        self.assertEqual([words(n) for n in root.findall("details/summary")], ["Voir image", "Plan de salle"])
        self.assertEqual([words(n) for n in root.findall("details/p")], ["IMAGE", "IMAGE"])
        self.assertEqual([words(n) for n in root.findall("p") if words(n)], ["Avant", "Après"])
        self.assertEqual(result.images, 2)
        self.assertNotIn("photo", result.html)
        self.assertNotIn("<img", result.html)

    def test_liens_et_champs(self):
        target = "https://exemple.test/chercher?q=a&amp;lang=fr"
        body = ('<w:p><w:bookmarkStart w:id="1" w:name="Salle"/>'
                f'<w:hyperlink r:id="link1">{run("Calendrier")}</w:hyperlink>'
                f'<w:hyperlink w:anchor="Salle">{run("Retour")}</w:hyperlink>'
                f'<w:fldSimple w:instr=\' HYPERLINK "{target}" \'>{run("Champ")}</w:fldSimple>'
                '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
                f'<w:r><w:instrText>HYPERLINK "{target}"</w:instrText></w:r>'
                '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' + run("Complexe") +
                '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>')
        result = self.make(body, rels=f'<Relationship Id="link1" Target="{target}"/>')
        links = Tree(result.html).root.findall(".//a[@href]")
        self.assertEqual([words(a) for a in links], ["Calendrier", "Retour", "Champ", "Complexe"])
        self.assertEqual([a.get("href") for a in links], [target.replace("&amp;", "&"), "#Salle"] +
                         [target.replace("&amp;", "&")] * 2)
        self.assertTrue(all(a.get("target") == "_blank" and a.get("rel") == "noopener" for a in links))
        self.assertNotIn("href=", apercu_html(result.html, "Aperçu"))

    def test_formatage_segments(self):
        body = ('<w:p><w:r><w:rPr><w:b/><w:i/></w:rPr><w:t>{Salle}</w:t></w:r>'
                + run(". &amp; &lt;texte&gt;") + '<w:r><w:rPr><w:color w:val="000000"/></w:rPr><w:t> noir</w:t></w:r></w:p>')
        code = self.make(body).html
        self.assertIn("<strong><em>{Salle}</em></strong>. &amp; &lt;texte&gt; noir", code)
        self.assertNotIn("<span", code)

    def test_variable_repartie_sur_deux_runs(self):
        result = self.make("<w:p>" + run("Bonjour {Nom") + run(" du client}.") + "</w:p>")
        root = Tree(result.html).root
        self.assertEqual("".join("".join(n.itertext()) for n in root.findall("p/strong")), "{Nom du client}")
        self.assertEqual(words(root.find("p")), "Bonjour {Nom du client}.")
        self.assertIn("</strong>.</p>", result.html)

    def test_cellules_fusionnees(self):
        def cell(text, vm="", span=1):
            return (f'<w:tc><w:tcPr><w:gridSpan w:val="{span}"/>{vm}<w:vAlign w:val="center"/>'
                    '<w:tcMar><w:left w:w="240" w:type="dxa"/></w:tcMar></w:tcPr>' + para(text) + "</w:tc>")
        body = ('<w:tbl><w:tr>' + cell("AB", '<w:vMerge w:val="restart"/>', 2) + cell("C") +
                '</w:tr><w:tr>' + cell("", '<w:vMerge/>', 2) + cell("D") + "</w:tr></w:tbl>")
        root = Tree(self.make(body).html).root
        cells = root.findall("table/tr/td")
        self.assertEqual([words(c) for c in cells], ["AB", "C", "D"])
        self.assertEqual((cells[0].get("rowspan"), cells[0].get("colspan")), ("2","2"))
        self.assertIn("padding-left: 12pt", cells[0].get("style"))
        self.assertIn("vertical-align: middle", cells[0].get("style"))

    def test_lecture_minimale(self):
        self.make(para("Texte"))
        called = []
        original = ZipFile.read
        def record(z, name, *args):
            called.append(name)
            return original(z, name, *args)
        with patch.object(ZipFile, "read", record):
            convertir(self.path)
        self.assertEqual(called, ["word/document.xml"])

    def test_erreurs_et_protection_source(self):
        self.path.write_bytes(b"Document incomplet")
        with self.assertRaises(ErreurConversion):
            convertir(self.path)
        with self.assertRaises(ValueError):
            enregistrer(self.path, "<p>texte</p>", self.path)
        self.assertEqual(self.path.read_bytes(), b"Document incomplet")


if __name__ == "__main__":
    unittest.main()
