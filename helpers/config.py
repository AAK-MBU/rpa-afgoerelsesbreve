"""Module for general configurations of the process"""

import os

MAX_RETRY = 10

# ----------------------
# Queue population settings
# ----------------------
MAX_CONCURRENCY = 100  # tune based on backend capacity
MAX_RETRIES = 3  # transient failure retries per item
RETRY_BASE_DELAY = 0.5  # seconds (exponential backoff)


# ----------------------
# HVOR BREVET JOURNALISERES  —  MIDLERTIDIG, FJERNES I JANUAR
# ----------------------
# GetOrganized udskiftes med SBSYS, og i overgangen er GO lukket. Der oprettes
# ingen sager i perioden, så brevene kan ikke lægges på en sag; i stedet
# lægges de i barnets egen mappe på Befordrings teamsite, hvorfra de senere
# flyttes manuelt over i SBSYS.
#
#   True    brevet lægges i barnets mappe i SharePoint   (dec. - 4. januar)
#   False   brevet journaliseres på barnets sag i GO     (det normale)
#
# Bevidst en konstant her og ikke en miljøvariabel: robotterne kører uden
# .env-fil, så en variabel ville være noget, ingen fik sat.
#
# NÅR PERIODEN ER SLUT: sæt den til False og deploy. Derefter kan hele
# omlægningen fjernes — denne konstant, helpers/sharepoint_journalisering.py
# og SharePoint-grenen i processes/process_item.py. GO-grenen står urørt
# tilbage og er den, der skal blive.
JOURNALISER_TIL_SHAREPOINT = True


# ----------------------
# SharePoint
# ----------------------
# Samme teamsite, som afgørelsesbrevene blev lagt i, før de kom på sagen i GO.
# Opsætningen har stået her lige siden — nu er den i brug igen.
SHAREPOINT_SITE_URL = "https://aarhuskommune.sharepoint.com"

SHAREPOINT_SITE_NAME = "BudgetogRegnskab-Samarbejdsprojekter-Befordring"

DOCUMENT_LIBRARY = "Delte dokumenter"

SHAREPOINT_KWARGS = {
    "tenant": os.getenv("TENANT"),
    "client_id": os.getenv("CLIENT_ID"),
    "thumbprint": os.getenv("APPREG_THUMBPRINT"),
    "cert_path": os.getenv("GRAPH_CERT_PEM"),
    "site_url": f"{SHAREPOINT_SITE_URL}/",
    "site_name": SHAREPOINT_SITE_NAME,
    "document_library": DOCUMENT_LIBRARY,
}

# Mappen i dokumentbiblioteket, som hele overgangsperioden lægges i. Under den
# får hvert barn sin egen mappe, navngivet med CPR uden bindestreg — se
# helpers/sharepoint_journalisering.py.
#
# Navnet er Befordrings eget og staves præcis, som mappen hedder i SharePoint.
# Ændres det her, skal det ændres samme sted i rpa-befordring-kontrol, som
# lægger ansøgningernes bilag i de samme mapper.
PERIODE_FOLDER = "Periode fra GO til SBSYS"

# Den gamle mappe fra før GO. Står tilbage, fordi den stadig indeholder breve.
FOLDER_NAME = "Afgørelsesbreve"
