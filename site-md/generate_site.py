#!/usr/bin/env python3
"""Generate the static site and vineyard directory from DeNaturaVini.xlsx."""

from __future__ import annotations

import html
import re
from datetime import datetime, timezone
from pathlib import Path
from urllib.parse import urlencode, urlparse
from zoneinfo import ZoneInfo

try:
    import markdown
    import openpyxl
except ImportError as error:
    raise SystemExit(
        "Install the build dependencies with: "
        "python3 -m pip install Markdown openpyxl"
    ) from error


ROOT = Path(__file__).resolve().parent
WORKBOOK = ROOT / "DeNaturaVini.xlsx"
MARKDOWN_FILE = ROOT / "site.md"
HTML_FILE = ROOT / "index.html"
START_MARKER = "<!-- VIGNERONS:START -->"
END_MARKER = "<!-- VIGNERONS:END -->"
CALENDAR_START_MARKER = "<!-- CALENDAR:START -->"
CALENDAR_END_MARKER = "<!-- CALENDAR:END -->"
CALENDAR_FILE = ROOT / "DeNaturaVini-2026.ics"
EVENT_TIMEZONE = ZoneInfo("Europe/Paris")
EVENT_LOCATION = "Salle polyvalente, Saint-Julien-l'Ars (86), France"
EVENT_DESCRIPTION = "Salon des vins naturels De Natura Vini à Saint-Julien-l'Ars."
EVENT_SESSIONS = [
    {
        "key": "saturday",
        "label": "Samedi 12 décembre",
        "start": datetime(2026, 12, 12, 10, 0, tzinfo=EVENT_TIMEZONE),
        "end": datetime(2026, 12, 12, 18, 0, tzinfo=EVENT_TIMEZONE),
    },
    {
        "key": "sunday",
        "label": "Dimanche 13 décembre",
        "start": datetime(2026, 12, 13, 10, 0, tzinfo=EVENT_TIMEZONE),
        "end": datetime(2026, 12, 13, 17, 0, tzinfo=EVENT_TIMEZONE),
    },
]
EXPECTED_HEADERS = [
    "Appellation",
    "Domaine",
    "Nom",
    "Prénom",
    "Adresse2",
    "tél",
    "email",
    "site",
]


def cell_text(value: object) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def format_phone(value: str) -> str:
    digits = re.sub(r"\D", "", value)
    if len(digits) == 9:
        digits = "0" + digits
    if len(digits) == 10 and not value.startswith("+"):
        return " ".join(digits[index : index + 2] for index in range(0, 10, 2))
    return value


def load_vignerons(workbook_path: Path = WORKBOOK) -> list[dict[str, str]]:
    workbook = openpyxl.load_workbook(workbook_path, data_only=True, read_only=True)
    try:
        if "VIGNERON•ES•S" not in workbook.sheetnames:
            raise ValueError("La feuille « VIGNERON•ES•S » est introuvable dans le classeur.")
        sheet = workbook["VIGNERON•ES•S"]
        headers = [cell_text(value) for value in next(sheet.iter_rows(
            min_row=1, max_row=1, max_col=len(EXPECTED_HEADERS), values_only=True
        ))]
        if headers != EXPECTED_HEADERS:
            raise ValueError(
                "Les colonnes de la feuille « VIGNERON•ES•S » ne correspondent pas "
                f"au format attendu : {headers!r}"
            )

        records = []
        for row in sheet.iter_rows(min_row=2, max_col=len(EXPECTED_HEADERS), values_only=True):
            values = [cell_text(value) for value in row]
            if not any(values):
                continue
            appellation, domaine, nom, prenom, adresse, telephone, email, site = values
            records.append(
                {
                    "appellation": appellation,
                    "domaine": domaine,
                    "nom": nom,
                    "prenom": prenom,
                    "adresse": adresse,
                    "telephone": format_phone(telephone),
                    "email": email,
                    "site": site,
                }
            )
        if not records:
            raise ValueError("Aucune fiche vigneron n’a été trouvée dans le classeur.")
        return records
    finally:
        workbook.close()


def safe_website(value: str) -> str:
    parsed = urlparse(value)
    if parsed.scheme.lower() not in ("http", "https") or not parsed.netloc:
        return ""
    return value


def render_vignerons(records: list[dict[str, str]]) -> str:
    cards = []
    for record in records:
        appellation = html.escape(record["appellation"])
        domaine = html.escape(record["domaine"] or record["appellation"])
        people = html.escape(" ".join(
            value for value in (record["prenom"], record["nom"]) if value
        ))
        address = html.escape(record["adresse"]).replace("\n", "<br>")
        contact_links = []
        if record["telephone"]:
            phone = re.sub(r"[^0-9+]", "", record["telephone"])
            contact_links.append(
                f'<a href="tel:{html.escape(phone, quote=True)}">'
                f'{html.escape(record["telephone"])}</a>'
            )
        if re.fullmatch(r"[^@\s]+@[^@\s]+\.[^@\s]+", record["email"]):
            email = html.escape(record["email"], quote=True)
            contact_links.append(f'<a href="mailto:{email}">Email</a>')
        website = safe_website(record["site"])
        if website:
            url = html.escape(website, quote=True)
            contact_links.append(
                f'<a href="{url}" target="_blank" rel="noopener noreferrer">Site web</a>'
            )

        details = []
        if people:
            details.append(f'<p class="vigneron-people">{people}</p>')
        if address:
            details.append(f'<p class="vigneron-address">{address}</p>')
        if contact_links:
            details.append(
                '<ul class="vigneron-contacts">'
                + "".join(f"<li>{link}</li>" for link in contact_links)
                + "</ul>"
            )
        cards.append(
            '<article class="vigneron-card">'
            f'<p class="vigneron-appellation">{appellation}</p>'
            f"<h3>{domaine}</h3>"
            + "".join(details)
            + "</article>"
        )
    return (
        f"<p class=\"directory-count\">{len(records)} vignerons et vigneronnes</p>\n"
        '<div class="vigneron-grid">\n'
        + "\n".join(cards)
        + "\n</div>"
    )


def update_markdown(markdown_text: str, records: list[dict[str, str]]) -> str:
    start = markdown_text.find(START_MARKER)
    end = markdown_text.find(END_MARKER)
    if start == -1 or end == -1 or end < start:
        map_link = "[Consulter la carte des vignerons](https://www.google.com/maps/d/embed?mid=1c2KbdZiTzt6uQP1JS-NH06nPEkw)"
        map_position = markdown_text.find(map_link)
        next_section = markdown_text.find("\n## Amis et partenaires", map_position)
        if map_position == -1 or next_section == -1:
            raise ValueError("Impossible de localiser la section vignerons dans site.md.")
        table_start = markdown_text.find("\n| Appellation |", map_position)
        replace_start = table_start if table_start != -1 and table_start < next_section else map_position + len(map_link)
        markdown_text = (
            markdown_text[:replace_start]
            + "\n\n"
            + START_MARKER
            + "\n"
            + END_MARKER
            + markdown_text[next_section:]
        )
        start = markdown_text.find(START_MARKER)
        end = markdown_text.find(END_MARKER)

    content = render_vignerons(records)
    return (
        markdown_text[: start + len(START_MARKER)]
        + "\n\n"
        + content
        + "\n\n"
        + markdown_text[end:]
    )


def calendar_links() -> dict[str, str]:
    links = {}
    for session in EVENT_SESSIONS:
        google_parameters = {
            "action": "TEMPLATE",
            "text": "De Natura Vini — Salon des vins naturels",
            "dates": (
                session["start"].strftime("%Y%m%dT%H%M%S")
                + "/"
                + session["end"].strftime("%Y%m%dT%H%M%S")
            ),
            "ctz": "Europe/Paris",
            "details": EVENT_DESCRIPTION,
            "location": EVENT_LOCATION,
        }
        links[f"google-{session['key']}"] = (
            "https://calendar.google.com/calendar/render?"
            + urlencode(google_parameters)
        )
        outlook_parameters = {
            "subject": "De Natura Vini — Salon des vins naturels",
            "startdt": session["start"].isoformat(),
            "enddt": session["end"].isoformat(),
            "body": EVENT_DESCRIPTION,
            "location": EVENT_LOCATION,
        }
        links[f"outlook-{session['key']}"] = (
            "https://outlook.live.com/calendar/0/deeplink/compose?"
            + urlencode(outlook_parameters)
        )
    links["apple"] = CALENDAR_FILE.name
    return links


def ics_escape(value: str) -> str:
    return value.replace("\\", "\\\\").replace(";", "\\;").replace(",", "\\,").replace("\n", "\\n")


def render_ics() -> str:
    timestamp = datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%SZ")
    lines = ["BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//De Natura Vini//Salon 2026//FR", "CALSCALE:GREGORIAN", "METHOD:PUBLISH"]
    for session in EVENT_SESSIONS:
        start_utc = session["start"].astimezone(timezone.utc).strftime("%Y%m%dT%H%M%SZ")
        end_utc = session["end"].astimezone(timezone.utc).strftime("%Y%m%dT%H%M%SZ")
        lines.extend(
            [
                "BEGIN:VEVENT",
                f"UID:de-natura-vini-2026-{session['key']}@denaturavini.org",
                f"DTSTAMP:{timestamp}",
                f"DTSTART:{start_utc}",
                f"DTEND:{end_utc}",
                "SUMMARY:" + ics_escape("De Natura Vini — Salon des vins naturels"),
                "DESCRIPTION:" + ics_escape(EVENT_DESCRIPTION),
                "LOCATION:" + ics_escape(EVENT_LOCATION),
                "END:VEVENT",
            ]
        )
    lines.append("END:VCALENDAR")
    return "\r\n".join(lines) + "\r\n"


def update_calendar(markdown_text: str) -> str:
    start = markdown_text.find(CALENDAR_START_MARKER)
    end = markdown_text.find(CALENDAR_END_MARKER)
    if start == -1 or end == -1 or end < start:
        raise ValueError("Impossible de localiser les boutons d'agenda dans site.md.")

    links = calendar_links()
    sections = []
    for session in EVENT_SESSIONS:
        key = session["key"]
        label = html.escape(session["label"])
        sections.append(
            f'<div class="calendar-day"><p>{label} · '
            f'{session["start"]:%H} h–{session["end"]:%H} h</p>'
            f'<a class="calendar-button" href="{html.escape(links[f"google-{key}"], quote=True)}" target="_blank" rel="noopener noreferrer">Google Agenda</a>'
            f'<a class="calendar-button" href="{html.escape(links[f"outlook-{key}"], quote=True)}" target="_blank" rel="noopener noreferrer">Outlook</a>'
            "</div>"
        )
    section = (
        '<section class="calendar-actions" aria-label="Ajouter le salon à votre agenda">'
        "<h3>Ajouter à votre agenda</h3>"
        + "\n".join(sections)
        + '<a class="calendar-button calendar-download" href="'
        + html.escape(links["apple"], quote=True)
        + '" download>Apple Calendar · télécharger les deux dates (.ics)</a>'
        "</section>"
    )
    return (
        markdown_text[: start + len(CALENDAR_START_MARKER)]
        + "\n"
        + section
        + "\n"
        + markdown_text[end:]
    )


def render_page(markdown_text: str) -> str:
    body = markdown.markdown(
        markdown_text,
        extensions=["tables", "toc", "sane_lists"],
        output_format="html5",
    )
    navigation = [
        ("Accueil", "accueil"),
        ("Vignerons", "vignerons"),
        ("Amis & partenaires", "amis-et-partenaires"),
        ("Infos pratiques", "informations-pratiques"),
        ("Contact", "contacts"),
        ("Archives", "salons-passes"),
    ]
    links = "\n".join(
        f'<a href="#{html.escape(anchor)}">{html.escape(label)}</a>'
        for label, anchor in navigation
    )
    return f"""<!doctype html>
<html lang="fr">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <meta name="theme-color" content="#008f5b">
  <meta name="description" content="Le salon des vins naturels De Natura Vini à Saint-Julien-l'Ars, les 12 et 13 décembre 2026.">
  <title>De Natura Vini — Salon des vins naturels</title>
  <link rel="stylesheet" href="styles.css">
</head>
<body>
  <div class="notice-overlay" id="notice" role="dialog" aria-modal="true" aria-labelledby="notice-title" tabindex="-1">
    <div class="notice-box">
      <h2 id="notice-title">Information</h2>
      <p>Depuis quelques années, les « invitations » au salon ne correspondent plus à leur objectif initial : permettre la <strong>découverte</strong> des vins naturels. Leur numérisation a participé à leur multiplication et au fait qu’aujourd’hui, les entrées « invitées » représentent la majorité des entrées. Cela nous conduirait rapidement à un bilan négatif et à la fin du salon Denaturavini.</p>
      <p>Ces raisons nous ont donc amenées à ne plus accepter d’invitation, à réduire le coût de l’entrée à 5 € (6 € avant) et à proposer un tarif de 2 € aux moins de 26 ans.</p>
      <p>Nous vous remercions de votre compréhension.</p>
      <p class="notice-hint">Cliquez n’importe où pour fermer</p>
    </div>
  </div>
  <a class="skip-link" href="#contenu">Aller au contenu</a>
  <header class="site-header">
    <a class="wordmark" href="#accueil" aria-label="De Natura Vini, accueil">
      <img class="wordmark-mark" src="assets/grappe.svg" alt="">
      <span>De Natura Vini<small>Salon des vins naturels</small></span>
    </a>
    <nav class="desktop-nav" aria-label="Navigation principale">{links}</nav>
    <details class="site-menu">
      <summary>Explorer</summary>
      <nav aria-label="Navigation principale">{links}</nav>
    </details>
  </header>
  <main id="contenu" class="markdown-body">
{body}
  </main>
  <footer class="site-footer">
    <p>© 2026 De Natura Vini · L’abus d’alcool est dangereux pour la santé.</p>
  </footer>
  <script>
    const notice = document.getElementById("notice");
    notice.focus();
    document.addEventListener("click", () => notice.remove(), {{ once: true }});
    document.addEventListener("keydown", (event) => {{
      if (event.key === "Escape") notice.remove();
    }});
    const siteMenu = document.querySelector(".site-menu");
    siteMenu?.querySelector("nav")?.addEventListener("click", (event) => {{
      if (event.target instanceof Element && event.target.closest("a")) {{
        siteMenu.open = false;
      }}
    }});
  </script>
</body>
</html>
"""


def main() -> None:
    records = load_vignerons()
    markdown_text = MARKDOWN_FILE.read_text(encoding="utf-8")
    updated_markdown = update_markdown(markdown_text, records)
    updated_markdown = update_calendar(updated_markdown)
    MARKDOWN_FILE.write_text(updated_markdown, encoding="utf-8")
    HTML_FILE.write_text(render_page(updated_markdown), encoding="utf-8")
    CALENDAR_FILE.write_text(render_ics(), encoding="utf-8", newline="")
    print(f"Site statique généré : {HTML_FILE} ({len(records)} fiches vignerons)")


if __name__ == "__main__":
    main()
