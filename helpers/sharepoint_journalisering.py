"""Journalisering af afgørelsesbreve i SharePoint.

Midlertidigt alternativ til helpers/go_journalisering.py. GetOrganized
udskiftes med SBSYS, og i overgangen er GO lukket; i den periode lægges
brevene i stedet i barnets egen mappe på Befordrings teamsite, hvorfra de
senere flyttes manuelt over i SBSYS.

Hvilken af de to der bruges, afgøres af JOURNALISER_TIL_SHAREPOINT — se
helpers/config.py.

Strukturen er med vilje så enkel, som den kan være:

    Delte dokumenter/Periode fra GO til SBSYS/<navn> <cpr>/<brevets filnavn>

Én mappe pr. barn, og alle dokumenter smidt direkte i den. Ingen undermapper,
ingen metadata, intet sagsnummer — der ER ingen sag i perioden, og en
struktur, der skal pilles fra hinanden igen i januar, er ikke værd at bygge.

MAPPENAVNET ER EN AFTALE MELLEM TRE STEDER, og den eneste grund til at de
rammer den samme mappe:

    rpa-afgoerelsesbreve             dette modul
    rpa-befordring-kontrol           ansøgningernes bilag
    befordringssystemet (frontend)   linket sagsbehandleren klikker på

Alle tre bygger strengen "<adresseringsnavn> <ddmmåå-xxxx>" ud fra DE SAMME
to felter: Elev.adresseringsnavn og barnets CPR. Her kommer navnet med i
brevets data som barnets_fulde_navn, hvilket view_Letter_BevillingData
definerer som netop e.adresseringsnavn. Ændres formen ét sted, skal den
ændres alle tre, ellers havner brevene et andet sted end bilagene — og linket
peger på en mappe, der ikke findes.

Navnet frem for bare CPR, fordi Befordring selv opretter mapper i hånden og
har brug for at kunne se, hvis mappe er hvis. CPR'et står stadig i navnet, så
en mappe altid kan føres entydigt tilbage til ét barn.

VIGTIGT OM FEJLHÅNDTERING:
Sharepoint-klassen fanger som udgangspunkt alle undtagelser, printer dem og
returnerer None — også ved en mislykket upload. For en journalisering er det
ubrugeligt: et brev, der ikke nåede frem, må ikke se ud, som om det gjorde.
Derfor tjekkes det efter hver upload, at filen faktisk ligger i mappen, og der
rejses hvis ikke. ensure_folder rejser af sig selv (den er skrevet til det).
"""

import logging
import re

from mbu_msoffice_integration.sharepoint_class import Sharepoint

from helpers import config

logger = logging.getLogger(__name__)


# Tegn SharePoint ikke tillader i et mappenavn. Et dansk navn rammer dem ikke,
# men adresseringsnavn er fri tekst fra LOIS og skal ikke kunne vælte en
# journalisering. Samme liste som filnavnene renses med i
# rpa-befordring-kontrol og i frontendens sharepointMappe.ts.
_ULOVLIGE_TEGN = re.compile(r'[~"#%&*:<>?\\{|}]')


def _mappe_for_barn(navn: str, cpr: str) -> str:
    """Stien til barnets mappe, relativt til dokumentbiblioteket.

    Formen er "<adresseringsnavn> <ddmmåå-xxxx>" — se modulets docstring for
    hvorfor tre steder skal bygge den ens.

    Mellemrum i navnet slås sammen til ét, og tegn SharePoint ikke tillader
    erstattes med en bindestreg. Begge dele gøres NØJAGTIGT det samme sted i
    de to andre kodebaser; gør de ikke det, peger linket på en anden mappe end
    den, robotten lagde brevet i.

    Brevets data har allerede været igennem format_cpr og bærer en bindestreg
    på det her tidspunkt, men den sættes alligevel selv, så formen ikke
    afhænger af hvad der kom ind.

    Raises:
        ValueError: Hvis CPR ikke har ti cifre, eller navnet er tomt. Begge
            dele ville give en mappe, ingen kan finde igen — og brevet ville
            se ud, som om det var journaliseret.
    """

    cifre = re.sub(r"\D", "", str(cpr or ""))

    if len(cifre) != 10:
        raise ValueError(
            f"Kan ikke danne en SharePoint-mappe: fandt {len(cifre)} cifre i "
            "CPR, forventede 10."
        )

    rent_navn = _ULOVLIGE_TEGN.sub("-", " ".join(str(navn or "").split()))

    if not rent_navn:
        raise ValueError(
            "Kan ikke danne en SharePoint-mappe: barnet har intet navn "
            "(barnets_fulde_navn er tomt)."
        )

    return f"{config.PERIODE_FOLDER}/{rent_navn} {cifre[:6]}-{cifre[6:]}"


def journaliser_brev(
    navn: str,
    cpr: str,
    file_name: str,
    file_bytes: bytes,
) -> str:
    """Læg brevet i barnets mappe i SharePoint. Returnerer stien til mappen.

    Args:
        navn:
            Barnets adresseringsnavn, som det står i Befordringssystemet.
            Kommer med i brevets data som barnets_fulde_navn.

        cpr:
            Barnets CPR. Med eller uden bindestreg — cifrene plukkes ud.

        file_name:
            Filnavnet, som brevet skal hedde. Indeholder allerede datoen, så
            to breve til det samme barn samme dag ER det samme brev lavet om;
            SharePoint erstatter det forrige, præcis som overwrite=true gør i
            GO.

        file_bytes:
            Selve dokumentet.

    Returns:
        Mappens sti i dokumentbiblioteket, til loggen og til beskeden tilbage
        i køen.

    Raises:
        RuntimeError: Hvis mappen ikke kunne oprettes, eller hvis filen ikke
            kan findes i mappen bagefter.
    """

    mappe = _mappe_for_barn(navn, cpr)

    sharepoint = Sharepoint(**config.SHAREPOINT_KWARGS)

    # Rejser selv, hvis den ikke kan oprette mappen, og returnerer True når
    # den rent faktisk oprettede den — værd at logge, fordi det betyder, at
    # det her er barnets første dokument i perioden.
    oprettet = sharepoint.ensure_folder(mappe)

    if oprettet:
        logger.info("Oprettede SharePoint-mappe %r til barnet.", mappe)

    sharepoint.upload_file_from_bytes(
        binary_content=file_bytes,
        file_name=file_name,
        folder_name=mappe,
    )

    # Uploaden siger ikke selv fra — se modulets docstring. Det eneste svar,
    # der kan stoles på, er at kigge efter filen bagefter.
    filer = sharepoint.fetch_files_list(folder_name=mappe)

    if filer is None:
        raise RuntimeError(
            f"Kunne ikke læse indholdet af SharePoint-mappen {mappe!r} efter "
            f"upload af {file_name!r}. Det er uvist, om brevet nåede frem."
        )

    if not any(fil.get("Name") == file_name for fil in filer):
        raise RuntimeError(
            f"{file_name!r} ligger ikke i SharePoint-mappen {mappe!r} efter "
            "uploaden. Brevet er IKKE journaliseret."
        )

    logger.info("Brevet %r er lagt i SharePoint-mappen %r.", file_name, mappe)

    return mappe
