"""Journalisering af afgørelsesbreve i SharePoint.

Midlertidigt alternativ til helpers/go_journalisering.py. GetOrganized
udskiftes med SBSYS, og i overgangen er GO lukket; i den periode lægges
brevene i stedet i barnets egen mappe på Befordrings teamsite, hvorfra de
senere flyttes manuelt over i SBSYS.

Hvilken af de to der bruges, afgøres af JOURNALISER_TIL_SHAREPOINT — se
helpers/config.py.

Strukturen er med vilje så enkel, som den kan være:

    Delte dokumenter/Periode fra GO til SBSYS/<cpr>/<brevets filnavn>

Én mappe pr. barn, navngivet med CPR uden bindestreg, og alle dokumenter
smidt direkte i den. Ingen undermapper, ingen metadata, ingen sagsnummer —
der ER ingen sag i den periode, og en struktur, der skal pilles fra hinanden
igen i januar, er ikke værd at bygge.

De samme mapper bruges af rpa-befordring-kontrol, som lægger ansøgningernes
bilag der. Derfor ligger mappenavnet i config og ikke her, og derfor skal CPR
staves på samme måde begge steder: ti cifre, ingen bindestreg.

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


def _mappe_for_cpr(cpr: str) -> str:
    """Stien til barnets mappe, relativt til dokumentbiblioteket.

    CPR skrives som ti cifre uden bindestrег — det er den form, der står i
    Befordringssystemets cpr_elev og i applikationens egne URL'er, og den som
    rpa-befordring-kontrol lægger ansøgningernes bilag under. Breve og bilag
    for det samme barn skal ende i den SAMME mappe, og det gør de kun, hvis
    navnet staves ens begge steder.

    Brevets data har allerede været igennem format_cpr og bærer en bindestreg
    på det her tidspunkt, så cifrene plukkes ud frem for at blive antaget.

    Raises:
        ValueError: Hvis der ikke er ti cifre at lave en mappe af. Et tomt
            eller forvansket CPR ville ellers give en mappe, ingen kan finde
            igen — og brevet ville se ud, som om det var journaliseret.
    """

    cifre = re.sub(r"\D", "", str(cpr or ""))

    if len(cifre) != 10:
        raise ValueError(
            f"Kan ikke danne en SharePoint-mappe af CPR {cpr!r}: "
            f"fandt {len(cifre)} cifre, forventede 10."
        )

    return f"{config.PERIODE_FOLDER}/{cifre}"


def journaliser_brev(
    cpr: str,
    file_name: str,
    file_bytes: bytes,
) -> str:
    """Læg brevet i barnets mappe i SharePoint. Returnerer stien til mappen.

    Args:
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

    mappe = _mappe_for_cpr(cpr)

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
