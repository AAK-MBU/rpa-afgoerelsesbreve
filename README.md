# rpa-afgoerelsesbreve

Danner afgørelsesbreve om skolekørsel ud fra skabelondata og journaliserer dem.

## Journalisering: GO eller SharePoint

GetOrganized udskiftes med SBSYS. Mens det står på, er GO lukket, og der
oprettes ingen sager — så brevene kan ikke lægges på en sag. I den periode
lægges de i stedet i barnets egen mappe på Befordrings teamsite:

```
Delte dokumenter/Periode fra GO til SBSYS/<cpr>/
```

Én mappe pr. barn, navngivet med CPR uden bindestreg, og dokumenterne direkte
i den. De samme mapper bruges af `rpa-befordring-kontrol`, som lægger
ansøgningernes bilag der — derfor skal CPR staves ens begge steder.

Hvilken vej der tages, styres af én konstant i `helpers/config.py`:

```python
JOURNALISER_TIL_SHAREPOINT = True
```

| Værdi | Hvad der sker |
|---|---|
| `True` | Brevet lægges i barnets mappe i SharePoint (dec. – 4. januar) |
| `False` | Brevet journaliseres på barnets sag i GO (det normale) |

Bevidst en konstant og ikke en miljøvariabel: robotterne kører uden `.env`-fil,
så en variabel ville være noget, ingen fik sat.

I SharePoint-tilstand kræves `sags_nummer` (`esdh_noegle`) ikke. Det er
pointen: i perioden har nye bevillinger ingen sag, og krævede vi den stadig,
ville brevet fejle på præcis de sager, omlægningen handler om.

**Når perioden er slut:** sæt konstanten til `False` og deploy. Derefter kan
hele omlægningen fjernes — konstanten, `helpers/sharepoint_journalisering.py`
og SharePoint-grenen i `processes/process_item.py`. GO-grenen står urørt
tilbage og er den, der skal blive.

**Dokumentet finaliseres aldrig**, hverken i GO eller SharePoint. Et
afgørelsesbrev skal kunne rettes af en sagsbehandler bagefter.

## Miljøvariabler

| Variabel | Bruges til |
|---|---|
| `TENANT`, `CLIENT_ID`, `APPREG_THUMBPRINT`, `GRAPH_CERT_PEM` | SharePoint-adgang |

GO's endpoint og login hentes pr. kørsel fra RPA-credential-storet, så et
skiftet kodeord virker uden en ny deployment.

## Kørsel

```sh
uv sync

python main.py --queue      # fyld køen
python main.py --process    # dan og journalisér brevene
python main.py --finalize   # markér som afsendt
```

## Filer

| Fil | Indhold |
|---|---|
| `processes/process_item.py` | Brevets data, blokvalg og journalisering |
| `helpers/block_handlers.py` | Blokke der kræver mere end et opslag |
| `helpers/go_journalisering.py` | Upload og journalisering i GO |
| `helpers/sharepoint_journalisering.py` | Upload til barnets mappe i SharePoint |
| `helpers/config.py` | `JOURNALISER_TIL_SHAREPOINT`, SharePoint-opsætning, kø-indstillinger |
| `helpers/mock_skabelonmotor.py` | Midlertidig in-process skabelonmotor |
