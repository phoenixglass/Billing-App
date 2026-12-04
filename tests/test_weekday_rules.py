"""
Unit tests for the daily billing schedule helpers in billing_rules.py.

Daily billing schedule:
- Professional (Claim Type CMS-1500) services bill every day of
  the week.
- IOP (including Telemed IOP) bills every day of the week, with no
  exceptions.
- Day Treatment is billed like IOP: every day of the week.
- Programming (Detox, Residential) bills Tuesday, Thursday, Friday, and
  weekends; non-billable Monday and Wednesday.
- E-care bills on Tuesdays only, regardless of Claim Type.
- Self Pay bills every service every day, with no exceptions.
- PHP (Partial Hospitalization) always goes to Melissa and isn't governed
  by this weekday schedule at all.

Optional per-run overrides (off by default):
- include_programming makes Programming billable on any weekday.
- Giving Cathy nothing for a run gives Jasmine the whole shared pool.
- Excluding Aetna keys off is_aetna_payer.

Cathy/Jasmine split (Insurance rows only): everything either would get is
split exactly in half every day, alternating Day A (Jasmine A-M, Cathy
N-Z) and Day B (the reverse) by calendar day — see split_day_for_date_token.
"""
import sys
from pathlib import Path

# Add parent directory to path to import billing_rules
sys.path.insert(0, str(Path(__file__).parent.parent))

from billing_rules import (
    _is_drug_screen,
    _is_ecare,
    _is_programming_service,
    is_aetna_payer,
    is_iop_service,
    is_day_treatment_service,
    bills_like_iop,
    is_non_billable_service_for_weekday,
    is_php_service,
    is_professional_claim_type,
    matches_any_term,
    parse_terms,
    parse_weekday_from_token,
    payer_excluded_by_division,
    split_day_for_date_token,
    SPLIT_DAY_A_ANCHOR,
    ReportExclusions,
    bcbs_payer_state,
    division_state,
    is_bcbs_location_mismatch,
)


def test_ecare_variants():
    """Test that all e-care variants are recognized."""
    assert _is_ecare('e-care')
    assert _is_ecare('e care')
    assert _is_ecare('ecare')
    assert _is_ecare('E-Care')
    assert _is_ecare('E Care')
    assert _is_ecare('ECare')
    assert _is_ecare('extended care')
    assert _is_ecare('Extended Care')
    assert _is_ecare('EXTENDED CARE')

    assert _is_ecare('service e-care session')
    assert _is_ecare('telehealth e care')
    assert _is_ecare('telehealth extended care')

    assert not _is_ecare('detox')
    assert not _is_ecare('residential')
    assert not _is_ecare('iop')


def test_drug_screen_variants():
    """Test that Utox / drug screen variants are recognized."""
    assert _is_drug_screen('Drug Screen')
    assert _is_drug_screen('drug screen')
    assert _is_drug_screen('Utox')
    assert _is_drug_screen('UTOX')
    assert _is_drug_screen('Urine Tox')
    assert _is_drug_screen('Drug Test')
    assert _is_drug_screen('UDS')

    assert not _is_drug_screen('Detox')
    assert not _is_drug_screen('IOP')
    assert not _is_drug_screen('Acupuncture')


def test_programming_service_classification():
    """Test that Programming services (Detox, Residential) are recognized.

    IOP is intentionally excluded: it bills every day of the week (see
    is_iop_service) rather than following the Programming schedule. PHP is
    also excluded: it always goes to Melissa (see is_php_service) rather
    than following the Programming schedule.
    """
    assert _is_programming_service('Detox')
    assert _is_programming_service('Residential')
    assert _is_programming_service('DETOX SERVICES')

    assert not _is_programming_service('IOP')
    assert not _is_programming_service('Partial Hospitalization')
    assert not _is_programming_service('PHP')
    assert not _is_programming_service('Acupuncture')
    assert not _is_programming_service('Individual Therapy')


def test_is_php_service_variants():
    """Test that PHP / Partial Hospitalization is recognized regardless of case."""
    assert is_php_service('PHP')
    assert is_php_service('php')
    assert is_php_service('Partial Hospitalization')
    assert is_php_service('PARTIAL HOSPITALIZATION')
    assert is_php_service('Partial Hospitalization - Program')

    assert not is_php_service('Detox')
    assert not is_php_service('Residential')
    assert not is_php_service('IOP')
    assert not is_php_service('')
    assert not is_php_service(None)
    # Real PHP service names from the report all count...
    assert is_php_service('PHP: Virtual')
    assert is_php_service('No Show: PHP Group')
    assert is_php_service('PHP Census Tracking')
    # ...but an e-care service that mentions PHP is e-care, not PHP.
    assert not is_php_service('E-care PHP Housing')
    assert _is_ecare('E-care PHP Housing')


def test_is_iop_service_variants():
    """Test that IOP, including Telemed IOP, is recognized regardless of case."""
    assert is_iop_service('IOP')
    assert is_iop_service('iop')
    assert is_iop_service('Telemed IOP')
    assert is_iop_service('TELEMED IOP')
    assert is_iop_service('IOP - Group')

    assert not is_iop_service('Detox')
    assert not is_iop_service('Residential')
    assert not is_iop_service('')
    assert not is_iop_service(None)


def test_day_treatment_bills_every_day_like_iop():
    """Day Treatment is billed like IOP: every weekday, even on an 837I claim.

    Regression: "Telemed: Day Treatment Mass" on 837I matched none of the
    schedule's categories and was Unable to Bill every day.
    """
    assert is_day_treatment_service('Telemed: Day Treatment Mass')
    assert is_day_treatment_service('DAY TREATMENT')
    assert is_day_treatment_service('M-Virtual Day Treatment')
    assert not is_day_treatment_service('Treatment Plan Review')
    assert not is_day_treatment_service('IOP')
    assert not is_day_treatment_service('')
    assert not is_day_treatment_service(None)

    # IOP keeps meaning IOP; the every-day schedule covers both.
    assert not is_iop_service('Telemed: Day Treatment Mass')
    assert bills_like_iop('Telemed: Day Treatment Mass')
    assert bills_like_iop('Telemed: IOP')
    assert not bills_like_iop('Case Management')

    for weekday in range(7):
        assert not is_non_billable_service_for_weekday(
            'Telemed: Day Treatment Mass', weekday), weekday


def test_ecare_is_tuesday_only_for_every_claim_type():
    """E-care bills on Tuesdays only, whatever the Claim Type: a Professional
    (CMS-1500) e-care row is Unable to Bill on every other day, the
    same as an 837I one. Self Pay is still the one exception."""
    for weekday in range(7):
        expected_non_billable = weekday != 1
        for is_professional in (True, False):
            for service in ('e-care', 'E-CARE Housing Cost', 'E-Care Scholarship'):
                assert is_non_billable_service_for_weekday(
                    service, weekday, is_professional=is_professional
                ) == expected_non_billable, (service, weekday, is_professional)
        assert not is_non_billable_service_for_weekday(
            'e-care', weekday, is_professional=True, self_pay=True)


def test_claim_type_professional():
    """Claim Type CMS-1500 (case/whitespace-insensitive) is Professional.
    UB-04 is not: it's the paper form of the 837I institutional claim."""
    assert is_professional_claim_type('CMS-1500')
    assert is_professional_claim_type('cms-1500')
    assert is_professional_claim_type('  CMS-1500  ')

    assert not is_professional_claim_type('UB-04')
    assert not is_professional_claim_type('ub-04')
    assert not is_professional_claim_type('  UB-04  ')
    assert not is_professional_claim_type('Standard Invoice')

    assert not is_professional_claim_type('837I')
    assert not is_professional_claim_type('')
    assert not is_professional_claim_type(None)


def test_professional_bills_every_day():
    """A row flagged is_professional=True is billable on every weekday."""
    for weekday in range(7):
        assert not is_non_billable_service_for_weekday('Individual Therapy', weekday, is_professional=True)
        assert not is_non_billable_service_for_weekday('Detox', weekday, is_professional=True)
        # e-care is the exception: Tuesday-only even when Professional
        # (see test_ecare_is_tuesday_only_for_every_claim_type).


def test_monday_and_wednesday_programming_non_billable():
    """Monday and Wednesday: Programming and e-care are non-billable, but IOP is billable."""
    for weekday in (0, 2):
        assert is_non_billable_service_for_weekday('Detox', weekday)
        assert is_non_billable_service_for_weekday('Residential', weekday)
        assert not is_non_billable_service_for_weekday('IOP', weekday)
        assert is_non_billable_service_for_weekday('e-care', weekday)
        assert is_non_billable_service_for_weekday('extended care', weekday)

        # Non-professional, non-programming services aren't addressed by the
        # schedule at all, so they're non-billable too.
        assert is_non_billable_service_for_weekday('Acupuncture', weekday)


def test_tuesday_programming_and_ecare_billable():
    """Tuesday: Programming (including e-care) is billable."""
    weekday = 1
    assert not is_non_billable_service_for_weekday('Detox', weekday)
    assert not is_non_billable_service_for_weekday('Residential', weekday)
    assert not is_non_billable_service_for_weekday('IOP', weekday)
    assert not is_non_billable_service_for_weekday('e-care', weekday)
    assert not is_non_billable_service_for_weekday('extended care', weekday)


def test_thursday_friday_programming_billable_no_ecare():
    """Thursday and Friday: Programming billable, e-care is not."""
    for weekday in (3, 4):
        assert not is_non_billable_service_for_weekday('Detox', weekday)
        assert not is_non_billable_service_for_weekday('Residential', weekday)
        assert not is_non_billable_service_for_weekday('IOP', weekday)
        assert is_non_billable_service_for_weekday('e-care', weekday)
        assert is_non_billable_service_for_weekday('extended care', weekday)


def test_weekend_programming_billable_no_ecare():
    """Saturday and Sunday: Programming billable, e-care is not."""
    for weekday in (5, 6):
        assert not is_non_billable_service_for_weekday('Detox', weekday)
        assert not is_non_billable_service_for_weekday('Residential', weekday)
        assert not is_non_billable_service_for_weekday('IOP', weekday)
        assert is_non_billable_service_for_weekday('e-care', weekday)
        assert is_non_billable_service_for_weekday('extended care', weekday)


def test_iop_billable_every_day():
    """IOP (including Telemed IOP) is billable every day of the week, no exceptions."""
    for weekday in range(7):
        assert not is_non_billable_service_for_weekday('IOP', weekday)
        assert not is_non_billable_service_for_weekday('Telemed IOP', weekday)
        assert not is_non_billable_service_for_weekday('IOP - Group', weekday)


def test_self_pay_every_service_every_day_no_exceptions():
    """self_pay=True: every service billable every day, no exceptions (including e-care)."""
    for weekday in range(7):
        assert not is_non_billable_service_for_weekday('Detox', weekday, self_pay=True)
        assert not is_non_billable_service_for_weekday('Residential', weekday, self_pay=True)
        assert not is_non_billable_service_for_weekday('Partial Hospitalization', weekday, self_pay=True)
        assert not is_non_billable_service_for_weekday('IOP', weekday, self_pay=True)
        assert not is_non_billable_service_for_weekday('Acupuncture', weekday, self_pay=True)
        assert not is_non_billable_service_for_weekday('Individual Therapy', weekday, self_pay=True)
        assert not is_non_billable_service_for_weekday('Drug Screen', weekday, self_pay=True)
        assert not is_non_billable_service_for_weekday('Utox', weekday, self_pay=True)
        assert not is_non_billable_service_for_weekday('e-care', weekday, self_pay=True)
        assert not is_non_billable_service_for_weekday('extended care', weekday, self_pay=True)


def test_split_day_alternates_every_calendar_day():
    """09/23/2026 is Day A; every calendar day after it flips, weekends included."""
    assert SPLIT_DAY_A_ANCHOR.strftime("%m%d%Y") == "09232026"
    expected = {
        "09222026": "B",  # Tuesday
        "09232026": "A",  # Wednesday (the anchor)
        "09242026": "B",  # Thursday
        "09252026": "A",  # Friday
        "09262026": "B",  # Saturday
        "09272026": "A",  # Sunday
        "09282026": "B",  # Monday
        "12312026": "B",  # across a month and year boundary...
        "01012027": "A",  # ...still alternates
    }
    for token, day in expected.items():
        assert split_day_for_date_token(token) == (day, False), token


def test_split_day_falls_back_to_today_for_a_bad_token():
    day, did_fallback = split_day_for_date_token("notadate")
    assert day in ("A", "B")
    assert did_fallback is True
    day, did_fallback = split_day_for_date_token(None)
    assert day in ("A", "B")
    assert did_fallback is True


def test_payer_excluded_by_division():
    """Funding-source-by-division exclusion: both lists must match, both must be non-empty."""
    payer_terms = ["BCBS", "Beacon"]
    division_terms = ["Residential", "Detox", "OP Wilton"]

    # Payer and division both match (case-insensitive substring).
    assert payer_excluded_by_division("BCBS of MA", "Residential", payer_terms, division_terms)
    assert payer_excluded_by_division("beacon health", "OP Wilton Detox", payer_terms, division_terms)
    # Multiple funding sources and multiple divisions combine as a cross
    # product: any listed payer within any listed division is excluded.
    assert payer_excluded_by_division("Beacon", "Detox", payer_terms, division_terms)

    # Payer matches but division doesn't.
    assert not payer_excluded_by_division("BCBS of MA", "OP Canaan", payer_terms, division_terms)
    # Division matches but payer doesn't.
    assert not payer_excluded_by_division("Aetna", "Residential", payer_terms, division_terms)
    # Neither list given: never excludes anything.
    assert not payer_excluded_by_division("BCBS", "Residential", [], division_terms)
    assert not payer_excluded_by_division("BCBS", "Residential", payer_terms, [])
    assert not payer_excluded_by_division("BCBS", "Residential", [], [])


def test_parse_weekday_from_token():
    """MMDDYYYY tokens parse to the correct weekday; invalid tokens fall back."""
    weekday, did_fallback = parse_weekday_from_token('07062026')  # Monday
    assert weekday == 0
    assert not did_fallback

    weekday, did_fallback = parse_weekday_from_token('07072026')  # Tuesday
    assert weekday == 1
    assert not did_fallback

    _, did_fallback = parse_weekday_from_token('not-a-date')
    assert did_fallback

    _, did_fallback = parse_weekday_from_token(None)
    assert did_fallback


def test_case_insensitive_matching():
    """Test that service matching is case-insensitive."""
    weekday = 0  # Monday

    assert is_non_billable_service_for_weekday('DETOX', weekday)
    assert is_non_billable_service_for_weekday('detox', weekday)
    assert is_non_billable_service_for_weekday('Detox', weekday)

    assert is_non_billable_service_for_weekday('RESIDENTIAL', weekday)
    assert is_non_billable_service_for_weekday('residential', weekday)

    assert is_non_billable_service_for_weekday('PARTIAL HOSPITALIZATION', weekday)
    assert is_non_billable_service_for_weekday('partial hospitalization', weekday)

    assert not is_non_billable_service_for_weekday('iop', weekday)
    assert not is_non_billable_service_for_weekday('IOP', weekday)


def test_report_exclusions():
    """ReportExclusions matches the per-report filters the app and CLI used
    to apply inline."""
    none = ReportExclusions()
    assert not none.excludes("Jasmine", "Aetna", "Detox Admission", "Residential")

    assert ReportExclusions(exclude_aetna=True).excludes("CB", "AETNA HMO", "Therapy", "")
    assert ReportExclusions(exclude_optum=True).excludes("Jasmine", "Optum", "Utox", "")
    assert not ReportExclusions(exclude_optum=True).excludes("Jasmine", "Optum", "Therapy", "")
    assert ReportExclusions(exclude_bcb_anthem_ct=True).excludes(
        "Jasmine", "BCB Anthem CT", "Residential Program", "")
    # The export's other spelling, "BCBS - Anthem CT", is the same payer.
    bcb = ReportExclusions(exclude_bcb_anthem_ct=True)
    assert bcb.excludes("Jasmine", "BCBS - Anthem CT", "Detox", "")
    assert bcb.excludes("Jasmine", "BCBS - Anthem CT", "Partial Hospitalization", "")
    assert not bcb.excludes("Jasmine", "BCBS - Anthem CT", "IOP NYC", "")
    # PHP is recognized as everywhere else: the abbreviation counts, and
    # e-care that mentions PHP doesn't.
    assert bcb.excludes("Jasmine", "BCBS - Anthem CT", "PHP: Virtual", "")
    assert bcb.excludes("Jasmine", "BCB Anthem CT", "No Show: PHP Group", "")
    assert not bcb.excludes("Jasmine", "BCBS - Anthem CT", "E-care PHP Housing", "")
    assert not bcb.excludes("Jasmine", "BCBS - Anthem NY", "Detox", "")
    assert not bcb.excludes("Jasmine", "BCBS - Other CT", "Detox", "")
    assert ReportExclusions(exclude_detox_residential=True).excludes(
        "CB", "Magellan", "Detox Admission", "")

    # Anthem is removed from Cathy's and Jasmine's reports only.
    anthem = ReportExclusions(exclude_anthem_cathy_jasmine=True)
    assert anthem.excludes("Cathy", "Anthem", "Therapy", "")
    assert anthem.excludes("Jasmine", "Anthem", "Therapy", "")
    assert not anthem.excludes("CB", "Anthem", "Therapy", "")
    assert anthem.split_exclusions("Anthem", "Therapy", "") == (True, True)

    # Free-text exclusions honor their scope; one scoped to a single member
    # of the split only excludes the row for that person.
    scoped = ReportExclusions(payer_terms=["cigna"], scope=["Jasmine"])
    assert scoped.excludes("Jasmine", "Cigna", "Therapy", "")
    assert not scoped.excludes("Cathy", "Cigna", "Therapy", "")
    assert scoped.split_exclusions("Cigna", "Therapy", "") == (True, False)
    assert ReportExclusions(service_terms=["group"]).split_exclusions(
        "Magellan", "Group Therapy", "") == (True, True)

    # Funding source by division needs both a payer and a division match.
    division = ReportExclusions(division_payer_terms=["bcbs"], division_terms=["detox"])
    assert division.excludes("Jasmine", "BCBS NY", "Therapy", "Detox")
    assert not division.excludes("Jasmine", "BCBS NY", "Therapy", "OP Wilton")


def test_bcbs_payer_state_is_the_trailing_state_code():
    """A BCBS payer's location is the state code it ends in, not the plan in
    the middle: "BCBS - Mass CT" is a CT funding source."""
    assert bcbs_payer_state("BCBS - Other CT") == "CT"
    assert bcbs_payer_state("BCBS - Mass CT") == "CT"
    assert bcbs_payer_state("BCBS - Anthem NY") == "NY"
    assert bcbs_payer_state("bcbs - other nj ") == "NJ"
    assert bcbs_payer_state("BCBS - Other MA") == "MA"
    assert bcbs_payer_state("BCB Anthem CT") == "CT"
    # Not BCBS, or BCBS with no recognizable location.
    assert bcbs_payer_state("Cigna CT") is None
    assert bcbs_payer_state("BCBS") is None
    assert bcbs_payer_state("Anthem BCBS") is None
    assert bcbs_payer_state("BCBS - Federal") is None
    assert bcbs_payer_state("BCBS - Other PA") is None
    assert bcbs_payer_state(None) is None


def test_division_state():
    """Every division on the list maps to its state; anything else is unknown."""
    expected = {
        "CT": ["Detox", "OP Canaan", "PHP Canaan", "CA - PHP", "OP Wilton", "Residential"],
        "NY": ["OP Chappaqua", "OP Huntington", "OP NYC"],
        "NJ": ["OP Ramsey"],
        "MA": ["OP Massachussets", "OP Massachusetts"],
    }
    for state, divisions in expected.items():
        for division in divisions:
            assert division_state(division) == state, division
    assert division_state("  op   nyc ") == "NY"
    # Other PHP divisions take the state of the location they name.
    assert division_state("NYC - PHP") == "NY"
    assert division_state("PHP NYC") == "NY"
    assert division_state("Chappaqua PHP") == "NY"
    assert division_state("PHP Huntington") == "NY"
    assert division_state("PHP - Wilton") == "CT"
    assert division_state("Ca-PHP") == "CT"
    assert division_state("PHP Ramsey") == "NJ"
    assert division_state("Mass PHP") == "MA"
    # No location, conflicting locations, or no PHP: not known.
    assert division_state("PHP") is None
    assert division_state("PHP NYC/Wilton") is None
    assert division_state("NYC Annex") is None
    assert division_state("Capital PHP") is None  # "ca" must be a whole word
    # Whole-value match only, and unlisted divisions are unknown.
    assert division_state("Extended Care") is None
    assert division_state("OP Wilton Annex") is None
    assert division_state("") is None
    assert division_state(None) is None


def test_is_bcbs_location_mismatch():
    assert is_bcbs_location_mismatch("BCBS - Other CT", "OP NYC")
    assert is_bcbs_location_mismatch("BCBS - Mass CT", "OP Massachussets")
    assert is_bcbs_location_mismatch("BCBS - Other NY", "OP Wilton")
    assert is_bcbs_location_mismatch("BCBS - Anthem CT", "OP Ramsey")
    assert not is_bcbs_location_mismatch("BCBS - Anthem CT", "Detox")
    assert not is_bcbs_location_mismatch("BCBS - Anthem NY", "OP NYC")
    # Unknown on either side is never a mismatch.
    assert not is_bcbs_location_mismatch("BCBS", "OP NYC")
    assert not is_bcbs_location_mismatch("BCBS - Other NY", "Extended Care")
    # CA - PHP is Canaan PHP, a CT division.
    assert is_bcbs_location_mismatch("BCBS - Other NY", "CA - PHP")
    assert not is_bcbs_location_mismatch("BCBS - Other CT", "CA - PHP")
    assert not is_bcbs_location_mismatch("Cigna CT", "OP NYC")


def test_aetna_payer():
    """Aetna is matched case-insensitively, including longer plan names."""
    assert is_aetna_payer('Aetna')
    assert is_aetna_payer('AETNA BETTER HEALTH')
    assert is_aetna_payer('aetna commercial')

    assert not is_aetna_payer('Humana')
    assert not is_aetna_payer('Oxford')
    assert not is_aetna_payer('')
    assert not is_aetna_payer(None)


def test_include_programming_override():
    """include_programming makes Programming billable on every weekday."""
    for weekday in range(7):
        assert not is_non_billable_service_for_weekday(
            'Detox Admission', weekday, include_programming=True)
        assert not is_non_billable_service_for_weekday(
            'Residential Program', weekday, include_programming=True)

    # Monday and Wednesday are the days the override actually changes.
    for weekday in (0, 2):
        assert is_non_billable_service_for_weekday('Detox', weekday)
        assert not is_non_billable_service_for_weekday(
            'Detox', weekday, include_programming=True)


def test_include_programming_leaves_other_rules_alone():
    """The override only affects Programming: e-care and everything else are unchanged."""
    for weekday in range(7):
        # e-care stays Tuesday-only.
        assert is_non_billable_service_for_weekday(
            'E-Care Individual', weekday, include_programming=True) == (weekday != 1)
        # Services outside the daily schedule stay non-billable.
        assert is_non_billable_service_for_weekday(
            'Individual Therapy', weekday, include_programming=True)
        # IOP still bills every day.
        assert not is_non_billable_service_for_weekday(
            'Telemed IOP', weekday, include_programming=True)


def test_parse_terms():
    """parse_terms splits on commas, trims whitespace, and drops empties."""
    assert parse_terms("Cigna, Humana") == ["Cigna", "Humana"]
    assert parse_terms(" Cigna ,, Humana ") == ["Cigna", "Humana"]
    assert parse_terms("") == []
    assert parse_terms(None) == []
    assert parse_terms("   ") == []


def test_matches_any_term():
    """matches_any_term is a case-insensitive substring match against any term."""
    assert matches_any_term("Cigna Behavioral Health", ["cigna"])
    assert matches_any_term("CIGNA", ["cigna", "humana"])
    assert matches_any_term("Humana Gold", ["cigna", "humana"])
    assert not matches_any_term("Aetna", ["cigna", "humana"])
    assert not matches_any_term("Aetna", [])
    assert not matches_any_term("Aetna", None)
    assert not matches_any_term("", ["cigna"])
    assert not matches_any_term(None, ["cigna"])


if __name__ == '__main__':
    test_ecare_variants()
    print("✓ test_ecare_variants passed")

    test_drug_screen_variants()
    print("✓ test_drug_screen_variants passed")

    test_programming_service_classification()
    print("✓ test_programming_service_classification passed")

    test_is_php_service_variants()
    print("✓ test_is_php_service_variants passed")

    test_is_iop_service_variants()
    print("✓ test_is_iop_service_variants passed")

    test_claim_type_professional()
    print("✓ test_claim_type_professional passed")

    test_professional_bills_every_day()
    print("✓ test_professional_bills_every_day passed")

    test_monday_and_wednesday_programming_non_billable()
    print("✓ test_monday_and_wednesday_programming_non_billable passed")

    test_tuesday_programming_and_ecare_billable()
    print("✓ test_tuesday_programming_and_ecare_billable passed")

    test_thursday_friday_programming_billable_no_ecare()
    print("✓ test_thursday_friday_programming_billable_no_ecare passed")

    test_weekend_programming_billable_no_ecare()
    print("✓ test_weekend_programming_billable_no_ecare passed")

    test_iop_billable_every_day()
    print("✓ test_iop_billable_every_day passed")

    test_self_pay_every_service_every_day_no_exceptions()
    print("✓ test_self_pay_every_service_every_day_no_exceptions passed")

    test_split_day_alternates_every_calendar_day()
    print("✓ test_split_day_alternates_every_calendar_day passed")

    test_split_day_falls_back_to_today_for_a_bad_token()
    print("✓ test_split_day_falls_back_to_today_for_a_bad_token passed")

    test_payer_excluded_by_division()
    print("✓ test_payer_excluded_by_division passed")

    test_parse_weekday_from_token()
    print("✓ test_parse_weekday_from_token passed")

    test_case_insensitive_matching()
    print("✓ test_case_insensitive_matching passed")

    test_report_exclusions()
    print("✓ test_report_exclusions passed")

    test_aetna_payer()
    print("✓ test_aetna_payer passed")

    test_include_programming_override()
    print("✓ test_include_programming_override passed")

    test_include_programming_leaves_other_rules_alone()
    print("✓ test_include_programming_leaves_other_rules_alone passed")

    test_parse_terms()
    print("✓ test_parse_terms passed")

    test_day_treatment_bills_every_day_like_iop()
    print("✓ test_day_treatment_bills_every_day_like_iop passed")

    test_ecare_is_tuesday_only_for_every_claim_type()
    print("✓ test_ecare_is_tuesday_only_for_every_claim_type passed")

    test_matches_any_term()
    print("✓ test_matches_any_term passed")

    test_bcbs_payer_state_is_the_trailing_state_code()
    print("✓ test_bcbs_payer_state_is_the_trailing_state_code passed")

    test_division_state()
    print("✓ test_division_state passed")

    test_is_bcbs_location_mismatch()
    print("✓ test_is_bcbs_location_mismatch passed")

    print("\nAll tests passed!")
