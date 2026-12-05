from pathlib import Path
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import Paragraph, Table, TableStyle
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.enums import TA_LEFT, TA_CENTER
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.worksheet.table import Table as XLTable, TableStyleInfo

ROOT = Path(__file__).resolve().parent
OUTPDF = ROOT / "output" / "pdf"
OUTXLSX = ROOT / "output" / "xlsx"
OUTPDF.mkdir(parents=True, exist_ok=True)
OUTXLSX.mkdir(parents=True, exist_ok=True)
PDF = OUTPDF / "DS1_Projet_Google_Forms_Excel_2Eco.pdf"
XLSX = OUTXLSX / "Reponses_Enquete_2Eco.xlsx"

font_path = Path("C:/Windows/Fonts/arial.ttf")
bold_path = Path("C:/Windows/Fonts/arialbd.ttf")
pdfmetrics.registerFont(TTFont("Arial", str(font_path)))
pdfmetrics.registerFont(TTFont("Arial-Bold", str(bold_path)))

W, H = A4
NAVY = colors.HexColor("#18224F")
BLUE = colors.HexColor("#334CB8")
PURPLE = colors.HexColor("#5434C8")
TEAL = colors.HexColor("#067D83")
GREEN = colors.HexColor("#108451")
ORANGE = colors.HexColor("#CC6A1B")
RED = colors.HexColor("#BE2452")
PALEBLUE = colors.HexColor("#EEF2FF")
PALETEAL = colors.HexColor("#E9F8F7")
PALEORANGE = colors.HexColor("#FFF3E8")
PALEPURPLE = colors.HexColor("#F4F0FF")
PALEGREEN = colors.HexColor("#ECF8F0")
GRAY = colors.HexColor("#59617D")
WHITE = colors.white

styles = {
    "body": ParagraphStyle("body", fontName="Arial", fontSize=7.6, leading=9.6, textColor=NAVY, spaceAfter=0),
    "small": ParagraphStyle("small", fontName="Arial", fontSize=6.7, leading=8.3, textColor=NAVY),
    "tiny": ParagraphStyle("tiny", fontName="Arial", fontSize=5.7, leading=7.0, textColor=NAVY),
    "table": ParagraphStyle("table", fontName="Arial", fontSize=6.25, leading=7.5, textColor=NAVY),
    "tablehead": ParagraphStyle("tablehead", fontName="Arial-Bold", fontSize=6.4, leading=7.5, textColor=WHITE),
    "center": ParagraphStyle("center", fontName="Arial", fontSize=7, leading=8.5, textColor=NAVY, alignment=TA_CENTER),
}

def para(text, style="body"):
    return Paragraph(text, styles[style])

def panel(c, x, top, w, h, title, accent, bg, tag=None):
    y = H - top - h
    c.setFillColor(colors.HexColor("#D6D9E7")); c.roundRect(x+1.5, y-2, w, h, 9, fill=1, stroke=0)
    c.setFillColor(bg); c.setStrokeColor(accent); c.setLineWidth(1.1); c.roundRect(x, y, w, h, 9, fill=1, stroke=1)
    hh = 19
    c.setFillColor(accent); c.roundRect(x, y+h-hh, w, hh, 9, fill=1, stroke=0)
    c.rect(x, y+h-hh, w, 6, fill=1, stroke=0)
    c.setFillColor(WHITE); c.setFont("Arial-Bold", 8)
    c.drawString(x+10, y+h-13, title)
    if tag:
        c.setFont("Arial-Bold", 6.1); c.drawRightString(x+w-9, y+h-12.5, tag)
    return y+h-hh-7

def text_box(c, x, top, w, text, style="body", color=NAVY):
    p = para(text, style)
    _, hh = p.wrap(w, 200)
    p.drawOn(c, x, H-top-hh)
    return top+hh

def line(c, x1, top, x2, color=colors.HexColor("#A8B0D2"), width=.5):
    c.setStrokeColor(color); c.setLineWidth(width); c.line(x1, H-top, x2, H-top)

def header(c, page):
    c.setFillColor(colors.HexColor("#251B68")); c.roundRect(23, H-68, W-46, 47, 13, fill=1, stroke=0)
    c.setFillColor(PURPLE); c.roundRect(27, H-63, 47, 37, 10, fill=1, stroke=0)
    c.setFillColor(WHITE); c.setFont("Arial-Bold", 14); c.drawCentredString(50.5, H-49, "DS1")
    c.setFont("Arial-Bold", 13); c.drawString(82, H-41, "DEVOIR DE SYNTHÈSE N° 1")
    c.setFont("Arial-Bold", 6.5); c.setFillColor(colors.HexColor("#FFE16B")); c.drawString(83, H-54, "Collecte de données · Google Forms · Excel")
    c.setFillColor(WHITE); c.roundRect(W-111, H-62, 77, 34, 7, fill=1, stroke=0)
    c.setFillColor(NAVY); c.setFont("Arial-Bold", 6.2); c.drawCentredString(W-72.5, H-39, "2ème ÉCONOMIE")
    c.setFillColor(GRAY); c.setFont("Arial", 6); c.drawCentredString(W-72.5, H-51, "Durée : 1 h · 2026 / 2027")
    c.setStrokeColor(colors.HexColor("#AAB0D0")); c.roundRect(26, 25, W-52, 20, 8, fill=0, stroke=1)
    c.setFillColor(NAVY); c.setFont("Arial-Bold", 6.2)
    c.drawString(35, 33, "Théorie / 4      Pratique / 16      Total / 20")
    c.setFont("Arial", 6.2)
    if page == 1:
        c.drawRightString(W-35, 33, "Suite de la partie pratique au verso · Page 1 / 2")
    else:
        c.drawRightString(W-35, 33, "8 + 22 + 25 min, puis 5 min de relecture · Page 2 / 2")

def section_heading(c, top, letter, title, points, accent=BLUE):
    c.setFillColor(accent); c.circle(34, H-top-7, 8, fill=1, stroke=0)
    c.setFillColor(WHITE); c.setFont("Arial-Bold", 8); c.drawCentredString(34, H-top-10, letter)
    c.setFillColor(NAVY); c.setFont("Arial-Bold", 9); c.drawString(48, H-top-10, title)
    c.setFillColor(GRAY); c.setFont("Arial-Bold", 7); c.drawRightString(W-28, H-top-10, points)

def draw_pdf():
    c = canvas.Canvas(str(PDF), pagesize=A4)
    c.setTitle("DS1 - Collecte de données, Google Forms et Excel - 2ème Économie")
    # PAGE 1
    header(c, 1)
    c.setFillColor(NAVY); c.setFont("Arial-Bold", 7)
    c.drawString(27, H-84, "Nom :")
    c.setStrokeColor(GRAY); c.line(50, H-86, 174, H-86)
    c.drawString(184, H-84, "Prénom :")
    c.line(222, H-86, 348, H-86)
    c.drawString(360, H-84, "Date :")
    c.line(386, H-86, W-29, H-86)

    section_heading(c, 101, "A", "PARTIE THÉORIQUE · COLLECTE DE DONNÉES", "8 min · 4 pts", BLUE)
    x, gap, full = 27, 9, W-54
    col = (full-gap)/2
    top = 116
    y1 = panel(c, x, top, col, 91, "EXERCICE 1 · Pourquoi collecter ?", PURPLE, PALEPURPLE, "1 pt")
    text_box(c, x+10, top+28, col-20, "Une entreprise veut mieux organiser la vente de goûters.\n<strong>a)</strong> À quoi lui servent les données recueillies ?<br/><strong>b)</strong> Quel mode convient pour connaître l’avis de nombreux élèves : formulaire, observation ou entretien ?", "small")
    c.setStrokeColor(colors.HexColor("#B7ABD9")); c.line(x+10, H-top-77, x+col-10, H-top-77)

    x2 = x+col+gap
    y2 = panel(c, x2, top, col, 91, "EXERCICE 2 · Question et réponse", TEAL, PALETEAL, "1 pt")
    text_box(c, x2+10, top+28, col-20, "Pour chaque exemple, indiquez le type de question (choix ou réponse libre) et le type de donnée obtenu.<br/><strong>1.</strong> Moyen de paiement principal : espèces, carte, mobile.<br/><strong>2.</strong> Dépenses par semaine en euros : ____ €.", "small")
    c.setStrokeColor(colors.HexColor("#9ECAC8")); c.line(x2+10, H-top-77, x2+col-10, H-top-77)

    top3 = 216
    panel(c, x, top3, full, 83, "EXERCICES 3 ET 4 · Préparer et lire les données", ORANGE, PALEORANGE, "1,5 pt")
    text_box(c, x+11, top3+28, full-22, "<strong>3.</strong> Avant d’exploiter un tableau de réponses, citez deux vérifications ou corrections utiles. <strong>(1 pt)</strong><br/><strong>4.</strong> Dans le fichier Excel fourni : quelle cellule contient la première dépense hebdomadaire ? Quelle plage contient les 40 réponses (sans l’en-tête) ? <strong>(0,5 pt)</strong>", "small")
    line(c, x+11, top3+72, W-38, colors.HexColor("#D4B18F"))
    text_box(c, x+11, top3+59, full-22, "<strong>Indice :</strong> les titres sont sur la première ligne; la première réponse commence juste en dessous.", "tiny")

    top4 = 308
    panel(c, x, top4, full, 76, "EXERCICE 5 · Comparer des réponses", RED, colors.HexColor("#FFF0F4"), "0,5 pt")
    text_box(c, x+11, top4+28, full-22, "Comparez les réponses « dépense hebdomadaire en euros » et « moyen de paiement ». Laquelle permet de calculer une moyenne ? Pour l’autre, quelle comparaison simple peut-on faire ? Justifiez brièvement.", "small")
    text_box(c, x+11, top4+58, full-22, "<strong>Indice :</strong> demandez-vous si les réponses sont des nombres mesurés ou des catégories.", "tiny")

    section_heading(c, 403, "B", "PARTIE PRATIQUE · GOOGLE FORMS ET EXCEL", "16 pts", BLUE)
    section_heading(c, 426, "1", "Activité 1 · Créer le formulaire Google Forms", "22 min · 7 pts", PURPLE)
    top5 = 442
    panel(c, x, top5, full, 283, "DOCUMENT 1 · Plan du formulaire « Budget et habitudes de consommation »", PURPLE, PALEPURPLE, "6 sections · 2 questions par section")
    text_box(c, x+11, top5+27, full-22, "Créez un formulaire anonyme. Chaque section contient <strong>deux questions</strong> : une question à options et une question qui donne une réponse numérique (montant, nombre ou note). Proposez au moins 3 options lorsque c’est pertinent. Rendre les questions obligatoires.", "small")
    rows = [
        [para("SECTION", "tablehead"), para("THÈME", "tablehead"), para("DEUX QUESTIONS À PRÉPARER", "tablehead")],
        [para("1", "table"), para("Profil", "table"), para("Tranche d’âge (options) · jours par semaine avec argent de poche (0–7)", "table")],
        [para("2", "table"), para("Budget disponible", "table"), para("Budget hebdomadaire (tranches en €) · adéquation du budget (note 1–5)", "table")],
        [para("3", "table"), para("Achats", "table"), para("Dépenses hebdomadaires (tranches en €) · nombre d’achats par semaine", "table")],
        [para("4", "table"), para("Paiement", "table"), para("Moyen principal (espèces / carte / mobile) · paiements par semaine", "table")],
        [para("5", "table"), para("Épargne", "table"), para("Épargne mensuelle (tranches en €) · montant mis de côté en €", "table")],
        [para("6", "table"), para("Bilan", "table"), para("Satisfaction du budget (note 1–5) · poste de dépense principal (options)", "table")],
    ]
    tbl = Table(rows, colWidths=[48, 111, full-22-159], rowHeights=[22, 27, 27, 27, 27, 27, 27])
    tbl.setStyle(TableStyle([
        ("BACKGROUND", (0,0), (-1,0), NAVY), ("BACKGROUND", (0,1), (-1,-1), WHITE),
        ("GRID", (0,0), (-1,-1), .45, colors.HexColor("#C5C9DC")),
        ("VALIGN", (0,0), (-1,-1), "MIDDLE"), ("LEFTPADDING", (0,0), (-1,-1), 6),
        ("RIGHTPADDING", (0,0), (-1,-1), 5), ("TOPPADDING", (0,0), (-1,-1), 3),
        ("BOTTOMPADDING", (0,0), (-1,-1), 3),
        ("BACKGROUND", (0,2), (-1,2), colors.HexColor("#F5F6FB")),
        ("BACKGROUND", (0,4), (-1,4), colors.HexColor("#F5F6FB")),
        ("BACKGROUND", (0,6), (-1,6), colors.HexColor("#F5F6FB")),
    ]))
    _, th = tbl.wrapOn(c, full-22, 200)
    tbl.drawOn(c, x+11, H-(top5+43)-th)
    text_box(c, x+11, top5+249, full-22, "Mise en forme : titre + courte description; un thème/couleur cohérent; tester les questions en aperçu. Ne demandez ni nom, ni adresse, ni donnée personnelle.", "small")
    text_box(c, x+11, top5+266, full-22, "Contrôle / barème : 6 sections · 12 questions (4 pts) · questions obligatoires et réponses à options/numériques (2 pts) · présentation et lien Classroom publié avec nom + « 2Eco » (1 pt).", "tiny")
    c.showPage()

    # PAGE 2
    header(c, 2)
    section_heading(c, 82, "B", "PARTIE PRATIQUE (SUITE)", "16 pts", BLUE)
    # Google Forms navigation plan, styled like the original document's section map.
    nav_top = 98
    panel(c, x, nav_top, full, 91, "DOCUMENT 2 · Plan de navigation du formulaire", PURPLE, PALEPURPLE, "Parcours de réponse")
    nav_labels = [("S1", "Profil"), ("S2", "Budget"), ("S3", "Achats"), ("S4", "Paiement"), ("S5", "Épargne"), ("S6", "Bilan"), ("FIN", "Envoyer")]
    nav_colors = [PURPLE, BLUE, ORANGE, RED, GREEN, TEAL, NAVY]
    card_w, card_h, nav_gap = 61, 38, 14
    nav_x0 = x+14
    card_top = nav_top+30
    for i, ((code, label), accent) in enumerate(zip(nav_labels, nav_colors)):
        cx = nav_x0+i*(card_w+nav_gap)
        cy = H-card_top-card_h
        c.setFillColor(colors.HexColor("#D6D9E7")); c.roundRect(cx+1, cy-1.5, card_w, card_h, 7, fill=1, stroke=0)
        c.setFillColor(WHITE if code == "FIN" else WHITE); c.setStrokeColor(accent); c.setLineWidth(1.2)
        c.roundRect(cx, cy, card_w, card_h, 7, fill=1, stroke=1)
        c.setFillColor(accent); c.setFont("Arial-Bold", 7); c.drawCentredString(cx+card_w/2, cy+24, code)
        c.setFillColor(NAVY); c.setFont("Arial-Bold", 6.2); c.drawCentredString(cx+card_w/2, cy+11, label)
        if i < len(nav_labels)-1:
            ax1 = cx+card_w+2
            ax2 = cx+card_w+nav_gap-3
            ay = cy+card_h/2
            c.setStrokeColor(GREEN); c.setFillColor(GREEN); c.setLineWidth(1.5)
            c.line(ax1, ay, ax2, ay)
            c.saveState(); c.translate(ax2, ay); pth=c.beginPath(); pth.moveTo(0,0); pth.lineTo(-4,2.6); pth.lineTo(-4,-2.6); pth.close(); c.drawPath(pth, fill=1, stroke=0); c.restoreState()
    text_box(c, x+12, nav_top+76, full-24, "Après chaque section, passez à la suivante; après S6, choisissez « Envoyer ». Testez l’enchaînement en aperçu.", "tiny")

    section_heading(c, 202, "2", "Activité 2 · Exploiter les réponses dans Excel", "25 min · 9 pts", TEAL)
    top6 = 218
    panel(c, x, top6, full, 76, "DOCUMENT 3 · Fichier de réponses", TEAL, PALETEAL, "40 réponses fictives")
    text_box(c, x+11, top6+28, full-22, "Ouvrez le fichier <strong>Reponses_Enquete_2Eco.xlsx</strong>, feuille « Réponses ». Il contient 40 réponses anonymes : tranche d’âge, budget, dépenses, achats, paiement, épargne et satisfaction.", "small")
    text_box(c, x+11, top6+57, full-22, "Le tableau initial va de A1 à H41. Gardez ensemble les valeurs de chaque ligne pendant le tri.", "tiny")

    top7 = 302
    panel(c, x, top7, full, 233, "ÉTAPE 1 · Mettre en forme, trier et compléter", BLUE, PALEBLUE, "7 pts")
    text_box(c, x+12, top7+27, full-24, "<strong>a)</strong> Présentez le tableau : titres visibles, colonnes ajustées, bordures ou style de tableau; format € pour les montants. <strong>(2 pts)</strong>", "body")
    line(c, x+12, top7+58, W-39)
    text_box(c, x+12, top7+67, full-24, "<strong>b)</strong> Faites un tri à deux niveaux sur tout le tableau : 1. dépenses hebdomadaires, de la plus grande à la plus petite; 2. paiement principal, de A à Z. <strong>(2 pts)</strong>", "body")
    line(c, x+12, top7+110, W-39)
    text_box(c, x+12, top7+119, full-24, "<strong>c)</strong> Ajoutez une ligne vierge formatée après les 40 réponses pour préparer une nouvelle saisie. <strong>(1 pt)</strong>", "body")
    text_box(c, x+12, top7+151, full-24, "<strong>d)</strong> Ajoutez une colonne après H, nommez-la « Commentaire » et ajustez sa largeur. <strong>(1 pt)</strong>", "body")
    text_box(c, x+12, top7+183, full-24, "<strong>e)</strong> Vérifiez que les données restent associées à leur numéro. <strong>(1 pt)</strong>", "body")
    text_box(c, x+12, top7+212, full-24, "<strong>Indice :</strong> sélectionnez le tableau entier avant le tri; pour ajouter, utilisez les commandes Insérer une ligne / Insérer une colonne.", "tiny")

    top8 = 544
    panel(c, x, top8, full, 98, "ÉTAPE 2 · Enregistrer et remettre", ORANGE, PALEORANGE, "2 pts")
    text_box(c, x+12, top8+28, full-24, "Enregistrez une copie sur le Bureau sous le nom exact : <strong>ds1-2eco-nomELEVE.xls</strong>. Remplacez « nomELEVE » par votre nom; confirmez le format Excel 97–2003 (.xls) si Excel le demande.", "body")
    text_box(c, x+12, top8+75, full-24, "Déposez le fichier enregistré dans le devoir correspondant sur Classroom. <strong>(2 pts)</strong>", "small")

    top9 = 654
    panel(c, x, top9, full, 70, "DOCUMENT 4 · Repères pour les questions de théorie", GREEN, PALEGREEN, "Aide")
    text_box(c, x+11, top9+27, full-22, "A : numéro · B : âge · C : budget · D : dépenses · E : achats · F : paiement · G : épargne · H : satisfaction. Ligne 1 : titres; lignes 2 à 41 : les 40 réponses.", "small")
    text_box(c, x+11, top9+55, full-22, "Avant les calculs, vérifiez les valeurs vides et les doublons.", "tiny")

    c.setFillColor(NAVY); c.setFont("Arial-Bold", 7)
    c.drawCentredString(W/2, H-737, "Contrôle final : 6 sections · 12 questions · fichier Excel déposé dans Classroom.")
    c.save()


def make_workbook():
    headers = ["N°", "Tranche d'âge", "Budget hebdo (€)", "Dépenses hebdo (€)", "Achats / semaine", "Paiement principal", "Épargne mensuelle (€)", "Satisfaction (1-5)"]
    age = ["15-16 ans", "16-17 ans", "17-18 ans"]
    pays = ["Espèces", "Carte", "Mobile"]
    rows = []
    for i in range(1, 41):
        a = age[(i*2 + i//4) % 3]
        budget = [10, 15, 20, 25, 30, 35, 40, 50][(i*3+i//5) % 8]
        expenses = min(budget + [0, 5, 10, 15][(i*2) % 4], 65)
        count = (i*7 + i//3) % 11
        payment = pays[(i*5 + i//6) % 3]
        saving = [0, 5, 10, 15, 20, 25, 30, 40][(i*3+i//7) % 8]
        satisfaction = 1 + ((i*3+i//4) % 5)
        rows.append([i, a, budget, expenses, count, payment, saving, satisfaction])
    wb = Workbook()
    ws = wb.active
    ws.title = "Réponses"
    ws.append(headers)
    for r in rows:
        ws.append(r)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = "A1:H41"
    ws.sheet_view.showGridLines = False
    widths = [8, 16, 19, 21, 19, 22, 22, 20]
    for col, width in enumerate(widths, 1):
        ws.column_dimensions[chr(64+col)].width = width
    head_fill = PatternFill("solid", fgColor="334CB8")
    for cell in ws[1]:
        cell.fill = head_fill
        cell.font = Font(name="Arial", bold=True, color="FFFFFF", size=10)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 32
    edge = Side(style="thin", color="D6DAE8")
    for row in ws.iter_rows(min_row=2, max_row=41, min_col=1, max_col=8):
        for cell in row:
            cell.font = Font(name="Arial", size=10, color="18224F")
            cell.alignment = Alignment(vertical="center", horizontal="center")
            cell.border = Border(bottom=edge)
            if cell.row % 2 == 0:
                cell.fill = PatternFill("solid", fgColor="F3F5FB")
        for idx in (3, 4, 7):
            row[idx-1].number_format = '€ #,##0.00'
    tab = XLTable(displayName="ReponsesEnquete", ref="A1:H41")
    tab.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showFirstColumn=False, showLastColumn=False, showRowStripes=True, showColumnStripes=False)
    ws.add_table(tab)
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.print_title_rows = "1:1"
    note = wb.create_sheet("À lire")
    note.sheet_view.showGridLines = False
    note["A1"] = "DS1 · 2ème Économie"
    note["A1"].font = Font(name="Arial", bold=True, size=16, color="334CB8")
    note["A3"] = "Les 40 lignes de la feuille Réponses sont des données fictives créées pour cet exercice."
    note["A3"].font = Font(name="Arial", size=11, color="18224F")
    note["A5"] = "Ne saisissez aucune donnée personnelle. Les réponses ne correspondent à aucun élève réel."
    note["A5"].font = Font(name="Arial", size=10, color="59617D")
    note.column_dimensions["A"].width = 100
    wb.save(XLSX)

draw_pdf()
make_workbook()
print(PDF)
print(XLSX)
