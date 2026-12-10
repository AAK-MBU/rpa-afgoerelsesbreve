"""Module to handle item processing"""
# from mbu_rpa_core.exceptions import ProcessError, BusinessError

import datetime
import json
import logging
import re

# import requests


from helpers import (
    block_handlers,
    config,
    go_journalisering,
    helper_functions,
    sharepoint_journalisering,
)
# 🔥 TEMPORARY - remove together with helpers/mock_skabelonmotor.py when the API is live
from helpers import mock_skabelonmotor

logger = logging.getLogger(__name__)

BLOCK_HEADER_PATTERN = re.compile(r"^Blok\s+([0-9]+(?:\.\s*[0-9]+)?[a-zA-Z]?)")


def process_item(item_data: dict, item_reference: str):
    """Function to handle item processing"""

    assert item_data, "Item data is required"
    assert item_reference, "Item reference is required"

    item_data["barnets_cpr"] = helper_functions.format_cpr(item_data.get("barnets_cpr"))

    # Initialize an empty dict to contain key overrides
    custom_key_overrides = {}

    # Retrieve the childs full name and parse the first name - afterwards add it to the item_dict as it is used as a placeholder in the template letter texts
    barnets_fulde_navn = item_data.get("barnets_fulde_navn")
    barnets_fornavn = barnets_fulde_navn.split()[0] if barnets_fulde_navn else ""
    item_data["barnets_fornavn"] = barnets_fornavn

    # Retrieve the hjaelpemidler - the key is a string but we need to convert it to a list of hjaelpemidler so the skabelonmotor can properly identify necessary placeholder texts to include
    hjaelpemidler_raw = item_data.get("hjaelpemidler")
    hjaelpemidler = [item.strip() for item in hjaelpemidler_raw.split(",")] if hjaelpemidler_raw else []
    custom_key_overrides["hjaelpemidler"] = hjaelpemidler

    # The template texts sometimes use only the decision part of the afgoerelsesbrev key, therefore we extract it into a separate value - it's later used as a custom key for several blocks
    afgoerelsesbrev = item_data.get("afgoerelsesbrev")
    afgoerelsesbrev_decision = (
        afgoerelsesbrev.split(":", 1)[0].strip()
        if afgoerelsesbrev
        else None
    )

    decision_lower = (afgoerelsesbrev_decision or "").lower()

    # A påtænkt afgørelse announces what we INTEND to decide; it grants nothing
    # and ends nothing. Several blocks are written for letters that actually
    # decide, so the two cases have to be told apart — see blocks 7.4 and 8 in
    # block_metadata below, and the letter title further down.
    er_paataenkt = "påtænkt" in decision_lower

    # FAIL-SAFE. A letter that refuses kørsel or ends it has no business
    # describing how that kørsel works, so everything block 6 is built from is
    # emptied here rather than guarded in each of its three parts.
    #
    # Block 6 was written on the assumption that an afslag carries no
    # kørselsrækker. It does not hold: a caseworker attached a kørselsrække to
    # a bevilling meant as an afslag, and block 6.1 duly told the family about
    # ferier and afbestilling for kørsel they had just been refused. Whether
    # the rækker should be there at all is a separate question — this makes the
    # letter correct either way.
    #
    # Both sources go, because block 6 has two:
    #   6.1 / 6.2  kørselstype and tillæg, from the kørselsrækker
    #   6.3        hjælpemidler, which hang off the BEVILLING and would
    #              otherwise still print "… skal bruge magnetsele under kørslen"
    #
    # Written back onto item_data, not just to the locals, so block 3's handler
    # sees it too. That closes a second hole in the same assumption: its own
    # afslag branch tests `== "Afslag"`, which a "Påtænkt afslag: …" letter
    # never matches, so a påtænkt afslag with rækker attached would have
    # printed "Kørslen bevilges i følgende form:".
    #
    # ophoersdato is included as its own signal because that, not the decision
    # text, is what block 3 already treats as "this letter ends the kørsel".
    afviser_eller_afslutter = (
        "afslag" in decision_lower
        or "ophør" in decision_lower
        or bool(item_data.get("ophoersdato"))
    )

    if afviser_eller_afslutter:
        item_data["koerselsraekker"] = []
        hjaelpemidler = []
        custom_key_overrides["hjaelpemidler"] = hjaelpemidler

    # The snippet below is responsible for a couple things:
    # 1. We extract koerselsraekker and sort them by their start and end dates, so that we can initialize a koersel_slutdato key, that is the end date of the latest koerselstype
    # 2. We create a list of koerselstyper, that is used in the skabelonmotor to correctly identify which text snippets to use with regards to koerselstyper
    # 3. We do the same for koerselstype_tillaeg
    # Note: koersel_startdato is a manual field supplied from the create-letter
    # modal and is intentionally NOT computed here.
    koerselsraekker = item_data.get("koerselsraekker") or []

    sorted_koerselsraekker = sorted(
        koerselsraekker,
        key=lambda row: (
            helper_functions.parse_date(row.get("bevilling_fra")),
            helper_functions.parse_date(row.get("bevilling_til")),
            str(row.get("koerselstype_key") or "").lower(),
            row.get("koersel_id") or 0,
        )
    )

    koerselstype_keys = []
    koerselstype_labels = []
    koerselstype_tillaeg = []

    if sorted_koerselsraekker:
        latest_koerselsraekke = max(
            sorted_koerselsraekker,
            key=lambda row: helper_functions.parse_date(row.get("bevilling_til"))
        )

        item_data["koersel_slutdato"] = latest_koerselsraekke.get("bevilling_til")

        for koerselsraekke in sorted_koerselsraekker:
            koerselstype_key = koerselsraekke.get("koerselstype_key")
            koerselstype_label = koerselsraekke.get("koerselstype")

            if koerselstype_key:
                koerselstype_keys.append(koerselstype_key)

            if koerselstype_label:
                koerselstype_labels.append(koerselstype_label)

            raw_tillaeg = koerselsraekke.get("koerselstype_tillaeg")

            if raw_tillaeg:
                koerselstype_tillaeg.extend(
                    item.strip()
                    for item in raw_tillaeg.split(",")
                    if item.strip()
                )


    # Used by the block engine for selecting snippets.
    #
    # DE-DUPLICATED, because the engine's "equals" branch appends one text per
    # item in the list. A bevilling normally holds several kørselsrækker of the
    # same type — morning and afternoon are two rows — so without this the
    # kørselstype paragraph was printed once per række rather than once. The
    # same goes for a tillæg granted on more than one række.
    #
    # dict.fromkeys keeps the first occurrence, and the rækker are already
    # sorted by date, so the order the snippets appear in does not change.
    #
    # THE KEYS ARE SPELLED THE WAY normalize_key LEAVES THEM — note that there
    # is no underscore in "koerselstypetillaeg". That is not a typo.
    #
    # The engine looks an override up by the block's mapping from the sheet,
    # run through normalize_key, which strips spaces AND underscores:
    #
    #     blok 6.2, mapping "Kørselstype tillæg" -> "koerselstypetillaeg"
    #
    # so an override stored under "koerselstype_tillaeg" was never found, and
    # block 6.2 — the paragraph explaining what a co-driver, fast forsæde,
    # egen ledsager or fast sæde actually is — rendered as nothing at all, in
    # every letter carrying a tillæg.
    #
    # It went unnoticed because the other two overrides are single words:
    # "koerselstype" and "hjaelpemidler" come through normalize_key unchanged
    # and so matched by coincidence. 6.2 is the only two-word mapping of the
    # three, and the only one that broke.
    #
    # It also looked half-right from the outside: the tillæg still appears in
    # the kørselsrække line under block 3.1, which reads koerselstype_tillaeg
    # straight off the række in block_handlers and never goes near an
    # override. The family saw the word, just never the explanation of it.
    #
    # Fixed here rather than in the engine ON PURPOSE. The real fix is for
    # api-skabelonmotor to normalize its override keys too, and that should be
    # raised with whoever owns it — but helpers/mock_skabelonmotor.py is a
    # stand-in that gets deleted the day that API goes live. Patching only the
    # mock would bring the bug straight back at the switchover. A key spelled
    # the way the engine searches works against both.
    custom_key_overrides["koerselstype"] = list(dict.fromkeys(koerselstype_keys))
    custom_key_overrides["koerselstypetillaeg"] = list(dict.fromkeys(koerselstype_tillaeg))

    # Used by normal placeholder replacement: {koerselstype}
    unique_koerselstype_labels = list(dict.fromkeys(koerselstype_labels))

    item_data["koerselstype"] = ", ".join(unique_koerselstype_labels)

    # Skolerejsekort details (transporttid i bus / antal skift) now live on the
    # koersel instead of being typed in at letter time. Take the first non-empty
    # value found across the koerselsraekker and expose each as a top-level
    # variable, so the template can use the {transporttid_i_bus} / {skift_med_bus}
    # placeholders.
    item_data["transporttid_i_bus"] = next(
        (
            str(koerselsraekke.get("transporttid_i_bus"))
            for koerselsraekke in sorted_koerselsraekker
            if koerselsraekke.get("transporttid_i_bus") not in (None, "")
        ),
        "",
    )

    # antal skift: take the first value present across the koerselsraekker.
    raw_skift = next(
        (
            koerselsraekke.get("skift_med_bus")
            for koerselsraekke in sorted_koerselsraekker
            if koerselsraekke.get("skift_med_bus") not in (None, "")
        ),
        None,
    )

    # The template reads "{skift_med_bus} skift". When nothing is entered, or 0
    # is entered, the caseworkers want it to read "uden skift" rather than
    # "0 skift" / a blank. Any positive count renders as the number ("2 skift").
    if raw_skift in (None, "", 0, "0"):
        item_data["skift_med_bus"] = "uden"
    else:
        item_data["skift_med_bus"] = str(raw_skift)

    # Egen befordring: the granted one-way driving distance ("Km i bil") lives
    # on the koersel as bevilget_koereafstand_pr_vej. From it we expose two
    # top-level placeholders for the egen-befordring block:
    #   {bevilget_koereafstand_pr_vej} — one-way distance ("Km i bil")
    #   {bevilget_koereafstand_pr_dag} — max per day ("Km pr dag (bil)")
    # Per day = one-way distance × the number of one-way trips the child is in
    # the car — see _ture_pr_dag. Danish letters use a comma as the decimal
    # separator (6,1 — not 6.1).
    # Picked on the KØRSELSTYPE, not on "has a distance". The old test was
    #
    #     bevilget_koereafstand_pr_vej not in (None, "")
    #
    # and 0 passes it. A bevilling with an egen befordring række of 36,1 km
    # and a cykelbus række of 0 km therefore matched the cykelbus — which
    # sorts first — and the letter reported "opgjort til 0 km" with a blank
    # recipient, because a cykelbus række has neither.
    #
    # The label is compared with spaces removed as well as the key, because
    # the lookup is not consistent about them ("Egen befordring" in the
    # Befordringstype table, "Egenbefordring" elsewhere).
    def _er_egen_befordring(koerselsraekke: dict) -> bool:
        key = str(koerselsraekke.get("koerselstype_key") or "").replace("-", "_")
        label = str(koerselsraekke.get("koerselstype") or "").lower().replace(" ", "")

        return key == "egen_befordring" or label == "egenbefordring"

    def _ture_pr_dag(koerselsraekke: dict) -> int:
        """How many one-way trips a day the kørselsrække pays for.

        Answered from the RUTETYPE alone. Both "Mellem …" routes cover the
        whole day and therefore two one-way trips; every "Fra X til Y" route
        covers one.

        That includes "Mellem skole, klub, og hjem", which does not follow
        from reading the name: it lists only afternoon legs, but Befordring
        grants driving all day under it. The prefix match gets it right; a
        rule written from the place names would not.

        Tidspunkt is deliberately not consulted, even where a row still has
        one. It answered the same question less precisely, and keeping it as a
        first source would mean two rules that can disagree — a row carrying
        "Morgen" on a "Mellem hjem og skole" rutetype would pay for one trip
        where the route grants two.

        Deliberately NOT the same question as harEftermiddagForRutetype in the
        frontend, which asks whether there IS an afternoon leg. "Fra skole til
        hjem" has one and is still a single trip, so reusing that rule here
        would double the km for four of the six rutetyper.

        Matched on the prefix rather than the two full names, because "Mellem"
        is what carries the meaning — and because the second comma in "Mellem
        skole, klub, og hjem" is spelled differently in Befordring's own
        documents than in the lookup table.

        Falls back to 1 where no rutetype is set, which is the under-reporting
        direction, so it is logged rather than left silent. rutetype_id is
        still nullable; once it is NOT NULL this cannot happen.
        """

        rutetype = str(koerselsraekke.get("rutetype") or "").strip().lower()

        if not rutetype:
            logger.warning(
                "Koerselsraekke %s har ingen rutetype - km pr. dag regnes som EN tur",
                koerselsraekke.get("koersel_id"),
            )
            return 1

        return 2 if rutetype.startswith("mellem") else 1

    egen_befordring_koersel = next(
        (
            koerselsraekke
            for koerselsraekke in sorted_koerselsraekker
            if _er_egen_befordring(koerselsraekke)
        ),
        None,
    )

    if egen_befordring_koersel:
        km_pr_vej = egen_befordring_koersel.get("bevilget_koereafstand_pr_vej")
        trips_per_day = _ture_pr_dag(egen_befordring_koersel)

        item_data["bevilget_koereafstand_pr_vej"] = helper_functions.format_danish_number(km_pr_vej)

        try:
            item_data["bevilget_koereafstand_pr_dag"] = helper_functions.format_danish_number(
                float(km_pr_vej) * trips_per_day
            )
        except (TypeError, ValueError):
            item_data["bevilget_koereafstand_pr_dag"] = ""

        # Who the kørselsgodtgørelse is actually paid to. Set per
        # kørselsrække in befordringssystemet — either a Part or a
        # forælder — and resolved to name and CPR by
        # view_Letter_Koerselsraekker. Hoisted to item_data because the
        # sentence lives in template block 6.1, which is letter-level text
        # and cannot reach into a kørselsrække.
        item_data["koerselsgodtgoerelse_modtager"] = (
            egen_befordring_koersel.get("koerselsgodtgoerelse_modtager") or ""
        )
        # Formatted as DDMMYY-XXXX, like barnets_cpr. The column stores ten
        # bare digits, and the letter is read by a citizen — a CPR without the
        # dash is not how anyone writes one.
        item_data["koerselsgodtgoerelse_modtager_cpr"] = helper_functions.format_cpr(
            egen_befordring_koersel.get("koerselsgodtgoerelse_modtager_cpr")
        )
    else:
        item_data["bevilget_koereafstand_pr_vej"] = ""
        item_data["bevilget_koereafstand_pr_dag"] = ""
        item_data["koerselsgodtgoerelse_modtager"] = ""
        item_data["koerselsgodtgoerelse_modtager_cpr"] = ""

    # Midlertidig kørsel (brækket ben) overrules block 6.1's kørselstype text.
    #
    # Block 6.1 normally picks its text from the KØRSELSTYPE: the engine looks
    # the granted type up among the entry keys in column A — "Rutekørsel",
    # "Skolerejsekort", "Egen befordring". A brækket ben-bevilling is granted
    # one of those same types, but the family is told something quite
    # different: no kørsel to hospital or doctor, afbestilling by 12.00 the
    # day before, SMS service, no replacement taxa after a forgæves tur. So
    # the sheet carries two further entries, which column C marks as covering
    # those same three kørselstyper:
    #
    #     Brækket ben (ungdomsuddannelse)   § 10
    #     Brækket ben (folkeskole)          § 26, stk. 2
    #
    # Nothing ever selected them. No kørselstype is named "Brækket ben
    # (folkeskole)", so the lookup could not reach either row, and every
    # midlertidig letter printed the ordinary kørselstype text instead.
    #
    # Passing the entry key as a custom_key switches block 6.1 from "equals"
    # (list of kørselstyper) to "custom" (one exact entry key), which is what
    # lets the afgørelsesbrev overrule the kørselstype for these letters only.
    #
    # Matched on the school form rather than on the paragraph — see
    # er_midlertidig_folkeskole / _ungdomsuddannelse just below. The paragraph
    # is the part that gets renumbered, and the two sources do not even spell
    # the word the same way: Afgoerelsesbrev says "ungdomssuddannelse" with a
    # double s, the sheet says "ungdomsuddannelse". The prefix "ungdoms"
    # covers both. Both flags require the letter to be midlertidig, so
    # "Afslag: § 33, stk. 3 (ungdomsskolen)" cannot fall in here.
    #
    # None for every other letter, which leaves block 6.1 on its default
    # "equals" condition and the kørselstype behaviour untouched — the same
    # arrangement block 8 uses.
    #
    # None for an afslag or an ophør too, and that one is not cosmetic. The
    # FAIL-SAFE at the top empties koerselsraekker, which is what the "equals"
    # lookup reads — that is how block 6 is kept off a letter that refuses or
    # ends kørsel. A custom_key does not read them at all, so without this
    # guard the override would walk straight past the fail-safe and tell a
    # refused family how to cancel the taxa they were just denied.
    afgoerelsesbrev_lower = str(afgoerelsesbrev or "").lower()

    er_midlertidig = "midlertidig" in afgoerelsesbrev_lower

    # WHICH law the midlertidig kørsel rests on, which is the whole point of
    # the distinction. § 10 is lov om befordringsrabat til uddannelsessøgende
    # i ungdomsuddannelser; § 26, stk. 2 is folkeskoleloven, the same law as
    # every ordinary bevilling. Blocks 9.1 and 9.2 below turn on this, and
    # they are the parts of the letter that cite legislation by name.
    er_midlertidig_ungdomsuddannelse = er_midlertidig and "ungdoms" in afgoerelsesbrev_lower
    er_midlertidig_folkeskole = er_midlertidig and "folkeskole" in afgoerelsesbrev_lower

    braekket_ben_entry = None

    if not afviser_eller_afslutter:
        if er_midlertidig_folkeskole:
            braekket_ben_entry = "Brækket ben (folkeskole)"

        elif er_midlertidig_ungdomsuddannelse:
            braekket_ben_entry = "Brækket ben (ungdomsuddannelse)"

    # Blocks 9.1 and 9.2 — klagevejledning and retsgrundlag.
    #
    # Both used to key off the bare word "midlertidig", which sent EVERY
    # midlertidig letter to the ungdomsuddannelse entry. A § 26, stk. 2
    # (brækket ben folkeskole) letter was therefore told it could not appeal
    # under "lov om befordringsrabat til uddannelsessøgende i
    # ungdomsuddannelser § 16, stk. 1", and was given that same act as its
    # retsgrundlag. Neither applies to a folkeskole pupil: § 26, stk. 2 IS
    # folkeskoleloven, so the appeal route is folkeskolelovens § 51, stk. 2 —
    # the standard text — and the retsgrundlag is folkeskoleloven with the
    # befordringsbekendtgørelse.
    #
    # So the folkeskole letters fall through to the standard entries, which
    # is both the correct law and what block 9.1 already does for the other
    # § 26, stk. 2 letters (sygdom, frit skolevalg, retten til at forblive).
    #
    # The sheet has no folkeskole-specific brækket ben entry in either block,
    # and column C lists the midlertidig folkeskole breve nowhere at all. If
    # Befordring wants wording that says "midlertidig befordring" for a
    # folkeskole pupil, that is a new row in each block plus a branch here —
    # until then the standard text is right, where the ungdomsuddannelse text
    # was wrong.
    if er_midlertidig_ungdomsuddannelse:
        klagevejledning = "Klagevejledning brækket ben ungdomsuddannelse"

    else:
        klagevejledning = "Klagevejledning"

    if afgoerelsesbrev == "Afslag: § 33, stk. 3 (ungdomsskolen)":
        regler = "Regler § 33, stk. 3 (ungdomsskoleloven)"

    elif er_midlertidig_ungdomsuddannelse:
        regler = "Regler brækket ben ungdomssuddanelse"

    else:
        regler = "Regler standard"

    # This metadata is used to handle various scenarios where the template text data is not simply selected by mapping the mapping_key to a text entry
    block_metadata = {
        "has_value": [
            "1.2",
            "3.2",
        ],
        "custom_key": {
            "1.1": item_data.get("brev_i_forbindelse_med"),
            # Only set for a brækket ben-bevilling — see above. None leaves
            # block 6.1 picking on the kørselstype as it always has.
            "6.1": braekket_ben_entry,
            "5": afgoerelsesbrev_decision,
            # Block 8's only entry is keyed on the bare word "Påtænkt", but the
            # decision is always "Påtænkt afslag" / "Påtænkt ophør" / "Påtænkt
            # bevilling". custom_key is an exact match, so passing the decision
            # never matched and the block was silently dropped from EVERY
            # påtænkt letter. Pass the word the entry is actually keyed on.
            #
            # None for every other letter: the block then keeps its default
            # "equals" condition, which looks the full afgørelsesbrev text up
            # among block 8's entries, finds nothing, and appends nothing.
            "8": "Påtænkt" if er_paataenkt else None,
            "9.1": klagevejledning,
            "9.2": regler,
        },
        "custom": {
            "3.1": block_handlers.handle_custom_koerselstyper,
            "4": block_handlers.handle_custom_institution,
        },
        # Nothing merges any more. "Herefter revurderes bevillingen." used to
        # be appended to block 3.1 when it held the one-kørselstype SENTENCE,
        # where a paragraph of its own under a single line read as a stray
        # remark. Block 3.1 is now always a bulleted list — Befordring dropped
        # the one-row variant — and a sentence appended to the last bullet
        # would read as part of that bullet. So 3.2 stays its own paragraph,
        # which is what it already did for every multi-row letter.
        "merge_into": {},

        "copy": {
            "7.3": ["3.1", "3.2"],
        },
        "custom_contains": {
            # Block 7.4 is "Alle bevillinger" — text that belongs on a letter
            # which actually GRANTS. The match is on any word of the decision
            # appearing in the entry key, so "Påtænkt bevilling" picked it up
            # through the word "bevilling" and was treated as a bevillingsbrev.
            # It is not one: nothing is granted until the påtænkt afgørelse has
            # been through partshøring and a real afgørelse follows.
            #
            # Empty mapping rather than a removed key: create_letter skips a
            # custom_contains block whose mapping is falsy.
            "7.4": "" if er_paataenkt else afgoerelsesbrev_decision,
        },
        "all": [
            "7.5",
        ],
    }

    request_data = item_data

    # This query is used to fetch the template data from our table of template data rows
    # We use an updated database instead of the actual docx/excel files to circumvent potential issues with regards to locked MSOffice files
    query = """
        SELECT TOP 1
            process_name,
            word_template,
            workbook_json
        FROM
            rpa.Templates
        WHERE
            process_name = :process_name
        ORDER BY
            last_updated DESC;
    """

    params = {
        "process_name": "afgoerelsesbreve"
    }

    df = helper_functions.read_sql(
        query=query,
        params=params,
        conn_string=helper_functions.get_db_connection_string()
    )

    if df.empty:
        raise Exception("No template found for process")

    row = df.iloc[0]

    request_data["dags_dato"] = datetime.datetime.now().strftime("%d-%m-%Y")
    request_data["skolens_navn"] = request_data.get("skole")

    # Format the child's CPR as XXXXXX-XXXX for the letter.
    request_data["barnets_cpr"] = helper_functions.format_cpr(request_data.get("barnets_cpr"))

    # All dates in the letter body should read "30. juli 2026" (Danish long
    # form). NB: dags_dato (the letterhead date) is intentionally NOT in this
    # list — it stays dd-mm-yyyy. Dates reach us in mixed formats (dd-mm-yyyy
    # from the views, ISO yyyy-mm-dd from the create-letter date pickers), so
    # format_danish_date parses both and leaves anything unparseable untouched.
    # This runs before the template placeholder replace AND before
    # resolve_blocks, so both the main template and the block texts get the
    # formatted dates.
    date_fields = (
        "modtagelsesdato",
        "sagsbehandlingsdato",
        "revurdering",
        "befordringsudvalg",
        "afstandskriterie_dato",
        "koersel_startdato",
        "koersel_slutdato",
        "dato_for_seneste_bevilling",
        "ophoersdato",
    )

    for field in date_fields:
        if request_data.get(field):
            request_data[field] = helper_functions.format_danish_date(request_data[field])

    # Same treatment for the numbers: Danish uses a comma as the decimal
    # separator, and the value arrives from the API as a float, so "6.8 km"
    # reached the letter instead of "6,8 km".
    #
    # gaaafstand_km is the only one that needs it — it is Elev.skoleafstand,
    # the sole FLOAT among the placeholders. transporttid_i_bus and
    # skift_med_bus are integers with no decimal to separate, and
    # bevilget_koereafstand_pr_vej / _pr_dag are already formatted where the
    # egen-befordring row is read.
    #
    # Before resolve_blocks for the same reason as the dates: both the main
    # template and the block texts have to see the formatted value.
    number_fields = ("gaaafstand_km",)

    for field in number_fields:
        if request_data.get(field) not in (None, ""):
            request_data[field] = helper_functions.format_danish_number(
                request_data[field]
            )

    # NB: the kørselsrække start/end dates (bevilling_fra/bevilling_til) are
    # intentionally NOT reformatted here — they are still sorted with
    # parse_date (which expects dd-mm-yyyy) inside the kørselstype block
    # handler. They are formatted for display in block_handlers
    # (_format_koerselsraekke) instead.

    # Retrieve the docx template and replace any placeholders
    template_binary_docx = row["word_template"]
    template_b64 = helper_functions.replace_template_placeholders(template_bytes=template_binary_docx, data=request_data)

    # Retrieve the template block data and handle any blocks that are specified in block_metadata dictionary
    blocks = json.loads(row["workbook_json"])
    resolved_blocks = helper_functions.resolve_blocks(blocks=blocks, block_metadata=block_metadata, item_data=item_data)

    # print()
    # print()
    # print()
    # print(resolved_blocks)
    # print()
    # print()
    # print()
    # import sys
    # sys.exit()

    # Letter title follows the decision type:
    #   Midlertidig kørsel -> "Afgørelse om midlertidig kørsel til NAVN"
    #   Påtænkt afgørelse  -> "Påtænkt afgørelse om kørsel til NAVN"
    #   Everything else    -> "Afgørelse om kørsel til NAVN"
    #
    # The date is appended to the file name so a second letter for the same
    # child does not overwrite the first. Without it the name was identical for
    # every letter of the same type to the same child, which is why only one
    # could exist at a time.
    #
    # Same-day letters still collide by design — the caseworker deletes the
    # earlier file when replacing it. Dropping seconds keeps the name readable
    # and matches how the files are looked for.
    if er_paataenkt:
        letter_title = f"Påtænkt afgørelse om kørsel til {barnets_fulde_navn}"
    elif "midlertidig" in decision_lower:
        letter_title = f"Afgørelse om midlertidig kørsel til {barnets_fulde_navn}"
    else:
        letter_title = f"Afgørelse om kørsel til {barnets_fulde_navn}"

    # dd-mm-yyyy, the same form as the letterhead date (dags_dato).
    file_name_date = datetime.datetime.now().strftime("%d-%m-%Y")

    for file_type in ["docx"]:
        file_name = f"{letter_title} - {file_name_date}.{file_type}"

        # ╔══════════════════════════════════════════════════════════════════╗
        # ║ 🔥 TEMPORARY MOCK - api-skabelonmotor is not yet live 🔥          ║
        # ║ While the API is not dockerised/online we build the letter        ║
        # ║ in-process via helpers.mock_skabelonmotor. When the API is         ║
        # ║ deployed, delete helpers/mock_skabelonmotor.py and restore the     ║
        # ║ HTTP call below.                                                   ║
        # ╚══════════════════════════════════════════════════════════════════╝
        file_bytes = mock_skabelonmotor.create_letter(
            data=request_data,
            block_data=resolved_blocks,
            custom_key_overrides=custom_key_overrides,
            file_type=file_type,
            file_name=file_name,
            template_b64=template_b64,
        )

        # --- ORIGINAL API CALL (restore when api-skabelonmotor is live) ---
        # request = {
        #     "data": request_data,
        #     "block_data": resolved_blocks,
        #     "custom_key_overrides": custom_key_overrides,
        #     "file_type": file_type,
        #     "file_name": file_name,
        #     "template_b64": template_b64,
        # }
        #
        # url = "http://localhost:8020/letter_creation/create_letter"
        #
        # response = requests.post(url, json=request, timeout=60)
        # response.raise_for_status()
        #
        # file_bytes = response.content

        # Journalisér brevet — i GO, eller i SharePoint i overgangsperioden.
        #
        # GO udskiftes med SBSYS, og mens det står på, er der ingen sag at
        # lægge brevet på. JOURNALISER_TIL_SHAREPOINT i helpers/config.py
        # afgør hvilken vej der tages, og står samme sted beskrevet med
        # hvordan omlægningen rulles tilbage igen.
        #
        # Dokumentet FINALISERES IKKE i nogen af tilfældene. GO låser et
        # færdiggjort dokument, og et afgørelsesbrev skal kunne rettes
        # bagefter — se helpers/go_journalisering.py, hvor der slet ikke
        # findes kode til at finalisere.
        if config.JOURNALISER_TIL_SHAREPOINT:
            # sags_nummer kræves IKKE her, og det er hele pointen: i perioden
            # oprettes der ingen GO-sag, så nye bevillinger har ingen
            # esdh_noegle. Krævede vi den stadig, ville brevet på netop de
            # sager fejle — altså dem, perioden handler om. Mappen findes på
            # barnets CPR i stedet.
            # barnets_fulde_navn er Elev.adresseringsnavn (se
            # view_Letter_BevillingData) — det SAMME felt frontenden bygger
            # linket af. Mappenavnet skal staves ens begge steder, ellers
            # peger linket et andet sted hen end brevet ligger.
            sharepoint_journalisering.journaliser_brev(
                navn=item_data.get("barnets_fulde_navn"),
                cpr=item_data.get("barnets_cpr"),
                file_name=file_name,
                file_bytes=file_bytes,
            )

        else:
            sags_nummer = str(item_data.get("sags_nummer") or "").strip()

            if not sags_nummer:
                raise ValueError(
                    "Brevet kan ikke journaliseres: bevillingen har intet "
                    "sags_nummer (esdh_noegle), så der er ingen sag i GO at "
                    "lægge det på."
                )

            go_journalisering.journaliser_brev(
                case_id=sags_nummer,
                file_name=file_name,
                file_bytes=file_bytes,
                document_title=letter_title,
                document_date=file_name_date,
            )
