"""The premium check keeps the all-in figure a quote prints (Dec 22 2026).

Run from the repo root:  python3 tests/premium_reconcile_test.py
Self-contained: text in the layout each quote prints, coverage figures as the model returned
them on the live generator (Railway log). No OpenAI calls. First test file for premium_reconcile.py.

Two totals the model had read correctly were lowered by the check:

  * WG Hotel, Kinsale 5M excess (CRC cover page + Kinsale's quote): Grand Total $31,554.06 on the
    cover page, Total Amount Due $29,652 on the carrier's page. The proposal showed $29,652.
  * Downtown Ocala, Southlake package: Total Package Cost $78,060.75 (GL part $70,411.77, liquor
    part $6,398.97, broker fee $1,250.00). The proposal showed GL $66,537.77 + EPLI $3,874.00 =
    $70,411.77 and no liquor line: $7,648.98 short. The log shows the same lowering on an MGM
    Hotels LLC run on Dec 21 (that quote was not on hand to replay).

What is checked:
  * fee and tax lines between a premium and an all-in total may add up as a subset (the
    terrorism column's tax is printed among them); for one premium the higher all-in total wins
  * a line inside one part of a package is inside the package
  * a GL host matched to one part of a liability package takes the package figures; a part with
    its own coverage is taken out at its own printed total; a part without one stays on GL and
    the review note says so (a Southlake package gets its liquor line from liquor_split.py)
  * what must not move: a carrier-only quote, a package with a property part, an optional part,
    a liquor line from another carrier, a higher total whose extra is not printed as fee lines,
    the Berkley case the module was written for
"""
import copy
import os
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)

import premium_reconcile as pr  # noqa: E402

PASS = 0


def check(cond, label):
    global PASS
    if not cond:
        print(f"FAIL: {label}")
        sys.exit(1)
    PASS += 1


# ── quote text, in the layout the quotes print ───────────────────────────────────────────────
KX_COVER = """--- Page 1 ---
CRC Insurance Services, Inc.
RE: WG Hotel, LLC - Excess Liability
Carrier: Kinsale Insurance Company (Non-Admitted)

Should coverage be elected as quoted per the attached, Premium and Commission are as follows:

Premium:                $29,402.00                           Option to Elect Terrorism Coverage
Policy Fee               $1,000.00
Carrier Policy Fee         $250.00                           TRIPRA Premium: APPLIES $1,470.00
Surplus Lines Tax          $882.06                           Additional Taxes: $44.10
Stamping Office Fee         $20.00                           Total Including TRIA(if elected) $33,068.16
Grand Total:            $31,554.06
"""
KX_CARRIER = """--- Page 3 ---
KINSALE INSURANCE COMPANY                         COMMERCIAL EXCESS LIABILITY QUOTE
Named Insured: WG Hotel, LLC
1. 4055 E Street Rd, Trevose, PA 19053

Premium:                                          $29,402                Minimum Earned Premium: 25.00%
Terrorism Premium                                  $1,470
(Optional):
Total Premium:                                    $29,402
Company Fees:                                        $250
Total Amount Due:                                 $29,652
Premium is 100.00% minimum and deposit.
Company Fees, if applicable, are fully earned.
""" + ("Terms and conditions of the excess liability quotation apply. " * 6)

SL_PAGE1 = """--- Page 1 ---
FUTURISTIC UNDERWRITERS                                                QUOTATION
                                              SOUTHLAKE SPECIALTY INSURANCE COMPANY
INSURED INFORMATION: DOWNTOWN OCALA LLC
COVERAGE - GENERAL LIABILITY

PREMIUM BREAKDOWN:
                                                                                                                         % Commission
                              Total General Liability Premium:          $ 67,078.00                                      15.0
                                Total Liquor Liability Premium: $ 6,096.00                                               15.0

                                           Total Package Premium: $ 73,174.00
                                                            Broker Fee: $ 1,250.00
                                                   Surplus Lines Tax: $ 3,614.80
                                                      Stamping Fee: $ 21.95
                                                    Fire Marshal tax: N/A
                                              Total Package Cost: $ 78,060.75

                                                  * Please see premium breakdown page attached for detail premium estimate
                                                   *Total Cost if TRIA is accepted: $ 78,712.02                                 *MEP :25 %
"""
SL_DEC = """--- Page 13 ---
                  COMMERCIAL GENERAL LIABILITY DECLARATIONS
Class Code - Classification                                                      Exposure      Rate            Premium
45193   Hotels and Motels - without pools or beaches - four stories or more       5,200,000      8.9868            $ 46,731
    See attached for full list of classes and premiums
                                                     STATE TAX OR OTHER (if applicable)               $ 3,333.77
                                                     TOTAL PREMIUM (SUBJECT TO AU-
                                                                                                      $ 70,411.77
                                                     DIT)
"""
SL_DETAIL = """--- Page 16 ---
PREMIUM BREAKDOWN

GENERAL LIABILITY                                      PREMIUM
 GL Premium                                            $61,242.73
 Additional Insured Premium                              $800.00
 Breach Response (Optional Coverage)                      $98.00
 EPLI (Optional Coverage)                               $3,874.00
 Enviro Pack (Optional Coverage)                         $100.00
 Workplace Violence (Optional Coverage)                  $153.00
 GL (CPC) Hired and Non-Owned Auto Liability             $750.00
 InnKeepers Liability                                     $60.00
TOTAL PREMIUM                                          $67,078.00
 Stamping Fee                                             $20.12
 Surplus Lines Tax                                      $3,313.65
TOTAL WITH FEE AND TAX                                 $70,411.77

LIQUOR LIABILITY                                       PREMIUM
 Liquor Premium                                         $6,096.00
TOTAL PREMIUM                                           $6,096.00
 Stamping Fee                                               $1.83
 Surplus Lines Tax                                       $301.14
TOTAL WITH FEE AND TAX                                  $6,398.97

TOTAL PACKAGE PREMIUM                                  $73,174.00
 Stamping Fee                                             $21.95
 Surplus Lines Tax                                      $3,614.80
TOTAL PACKAGE COST                                     $76,810.75
                                                  FUT 1021 04/24
"""
SL_TEXT = SL_PAGE1 + SL_DEC + SL_DETAIL

# A Southlake quote with no liquor part: page 1 prints the GL premium as the package premium.
SL_GL_ONLY = """--- Page 1 ---
FUTURISTIC UNDERWRITERS                                                QUOTATION
                                              SOUTHLAKE SPECIALTY INSURANCE COMPANY
PREMIUM BREAKDOWN:
                              Total General Liability Premium:          $ 67,078.00                                      15.0

                                           Total Package Premium: $ 67,078.00
                                                            Broker Fee: $ 1,250.00
                                                   Surplus Lines Tax: $ 3,313.65
                                                      Stamping Fee: $ 20.12
                                              Total Package Cost: $ 71,661.77
""" + SL_DEC + SL_DETAIL.split("LIQUOR LIABILITY")[0] + ("General liability quotation terms apply to this policy. " * 4)

# A package with a property part: the GL host must not be given the package figures.
SL_WITH_PROPERTY = """--- Page 1 ---
                                              SOUTHLAKE SPECIALTY INSURANCE COMPANY
PREMIUM BREAKDOWN:
                              Total General Liability Premium:          $ 67,078.00
                                Total Liquor Liability Premium: $ 6,096.00
                                       Total Property Premium: $ 4,000.00

                                           Total Package Premium: $ 77,174.00
                                                            Broker Fee: $ 1,250.00
                                                   Surplus Lines Tax: $ 3,812.40
                                                      Stamping Fee: $ 23.15
                                              Total Package Cost: $ 82,259.55
""" + SL_DEC + SL_DETAIL.split("TOTAL PACKAGE PREMIUM")[0] + ("General liability quotation terms apply to this policy. " * 4)

SL_LIQUOR_OPTIONAL = SL_TEXT.replace("Total Liquor Liability Premium: $ 6,096.00",
                                     "Total Liquor Liability Premium (optional, if elected): $ 6,096.00")

# Berkley GL (Jasmin Hospitality, the Oct 12 2026 case this module was written for)
BERKLEY = """--- Page 2 ---
BERKLEY HOSPITALITY                                   COMMERCIAL GENERAL LIABILITY QUOTE 6812287783
Berkley Assurance Company
Coverage Part                                                    Premium
Premises / Operations                                         $109,500.00
Hired and Non-Owned Auto Liability                              $1,583.00
Terrorism Risk Insurance Act                                      $125.00
Employment-Related Practices Liability                          $2,255.00
Total Advance Premium                                         $113,463.00

Total Premium                                                 $113,463.00
Total Surcharges, Taxes and Fees                                $6,636.32
Total including Premium, Surcharges, Taxes and Fees           $120,099.32
""" + ("Berkley general liability quotation terms and conditions. " * 5)

# One premium, a higher all-in total whose extra is not printed as fee lines: not taken.
TWO_TOTALS = """--- Page 1 ---
ACME SPECIALTY INSURANCE COMPANY                 EXCESS LIABILITY QUOTE
Total Premium:                                    $10,000.00
Company Fees:                                        $500.00
Total Amount Due:                                 $10,500.00

Payment plan
Premium:                                          $10,000.00
Total Cost if paid in installments:               $11,000.00
""" + ("Excess liability quotation terms and conditions apply here. " * 5)


SL = "SOUTHLAKE SPECIALTY INSURANCE COMPANY"
KINSALE = "Kinsale Insurance Company"


def run(covs, text, fname="quote.pdf"):
    d = {"coverages": copy.deepcopy(covs), "warnings": []}
    pr.run_premium_pass(d, [{"filename": fname, "text": text}])
    return d


def fig(d, key):
    c = d["coverages"][key]
    return (c.get("premium"), c.get("taxes_fees"), c.get("total_premium"))


def gl(premium, total, carrier=SL):
    return {"carrier": carrier, "premium": premium, "total_premium": total,
            "taxes_fees": round(total - premium, 2), "limits": []}


def adds_to(d, *keys):
    return round(sum(d["coverages"][k]["total_premium"] for k in keys), 2)


# ── fee lines may add up as a subset ─────────────────────────────────────────────────────────
check(pr._fees_add_up([1000.00, 250.00, 882.06, 44.10, 20.00], 2152.06), "cover page fees less the terrorism column's tax")
check(not pr._fees_add_up([1000.00, 250.00, 882.06, 44.10, 20.00], 2100.00), "no subset: not a set")
check(not pr._fees_add_up([2152.06], 2152.06), "a single line is the plain case, not a subset")
check(not pr._fees_add_up([], 100.0) and not pr._fees_add_up([10.0, 20.0], 0), "nothing to add up")
check(not pr._fees_add_up([1.0] * 13, 5.0), "too many lines to trust a subset")

# ── Kinsale excess: wholesaler's Grand Total against the carrier's Total Amount Due ─────────
KX = KX_COVER + KX_CARRIER
sets = {(s["mode"], s["P"], s["T"]) for s in pr._FileFigures("kx", KX).sets}
check(("triple", 29402.0, 31554.06) in sets, f"cover page reads as premium + fees = Grand Total: {sorted(sets, key=str)}")
check(("triple", 29402.0, 29652.0) in sets, "the carrier's own page is still a set")
check(not any(m == "triple" and t == 33068.16 for m, _p, t in sets), "the total with terrorism elected is not a set")

d = run({"umbrella": {"carrier": KINSALE, "premium": 29402, "taxes_fees": 2152.06, "total_premium": 31554.06}}, KX)
check(fig(d, "umbrella") == (29402.0, 2152.06, 31554.06), f"the all-in total the model read is kept: {fig(d, 'umbrella')}")
check(d["coverages"]["umbrella"]["premium_check"]["printed_total"] == 31554.06, "checked against the Grand Total")
check(d["warnings"] == [], f"nothing changed, no note: {d['warnings']}")

d = run({"umbrella": {"carrier": KINSALE, "premium": 29402, "taxes_fees": 250, "total_premium": 29652}}, KX)
check(fig(d, "umbrella") == (29402.0, 2152.06, 31554.06), f"a model that read the carrier's subtotal is raised: {fig(d, 'umbrella')}")
check(len(d["warnings"]) == 1 and "$31,554.06" in d["warnings"][0] and "$29,652.00" in d["warnings"][0], d["warnings"])

d = run({"umbrella": {"carrier": KINSALE, "premium": 29402, "taxes_fees": 250, "total_premium": 29652}}, KX_CARRIER)
check(fig(d, "umbrella") == (29402.0, 250.0, 29652.0), f"carrier's quote alone (no cover page): its total stands: {fig(d, 'umbrella')}")

d = run({"umbrella": gl(10000, 11000, "Acme Specialty Insurance Company")}, TWO_TOTALS)
check(fig(d, "umbrella") == (10000.0, 500.0, 10500.0),
      f"a higher total whose extra is not printed as fee lines is not taken: {fig(d, 'umbrella')}")

# ── Southlake package: the model's own figures from five live runs ───────────────────────────
ff = pr._FileFigures("sl", SL_TEXT)
check(ff.inside(6096.0, 73174.0) == "block" and ff.inside(67078.0, 73174.0) == "block", "the two parts add up to the package premium")
check(ff.inside(3874.0, 67078.0) == "block", "EPLI is one of the items of the GL part")
check(ff.inside(3874.0, 73174.0) == "block", "so EPLI is inside the package")
check(ff.inside(98.0, 73174.0) == "block" and ff.inside(1234.56, 73174.0) == "no", "cyber too; an amount that is nowhere is not")
check(ff.own_total(6096.0) == 6398.97 and ff.own_total(3874.0) is None, "the liquor part prints its own total with fee and tax")
pkg = ff.package_of({"mode": "triple", "P": 67078.0, "F": 3333.77, "T": 70411.77})
check(pkg is not None and (pkg[0]["P"], pkg[0]["T"]) == (73174.0, 78060.75), f"the GL part belongs to the $78,060.75 package: {pkg and pkg[0]}")
check([e["value"] for e in pkg[1]] == [6096.0], "its other part is the liquor premium")

LIVE = {
    "Dec 22 07:53 and Dec 21 15:09": (69300, 74186.75, {}),
    "Dec 22 08:21 (EPLI tax taken off the total)": (69300, 73994.21, {}),
    "EPLI returned by the model": (69300, 74186.75, {"epli": {"carrier": SL, "premium": 3874, "total_premium": 3874}}),
    "model read the GL part only": (67078, 70411.77, {}),
    "model left the liquor part out": (63204, 66537.77, {}),
}
# Since the liquor split (liquor_split.py, Dec 22 2026) a Southlake package gets its liquor part as
# its own line, so these runs now end on three lines that add up to Total Package Cost.
for name, (p, t, extra) in LIVE.items():
    d = run(dict({"general_liability": gl(p, t)}, **extra), SL_TEXT)
    check(fig(d, "general_liability") == (63204.0, 4583.78, 67787.78), f"{name}: GL keeps the broker fee: {fig(d, 'general_liability')}")
    check(fig(d, "liquor_liability") == (6096.0, 302.97, 6398.97), f"{name}: liquor at its own printed figures: {fig(d, 'liquor_liability')}")
    check(fig(d, "epli") == (3874.0, 0, 3874.0), f"{name}: EPLI {fig(d, 'epli')}")
    check(adds_to(d, "general_liability", "liquor_liability", "epli") == 78060.75, f"{name}: the lines add up to Total Package Cost")
    pc = d["coverages"]["general_liability"]["premium_check"]
    check(pc["printed_total"] == 78060.75 and pc["printed_premium"] == 73174.0, f"{name}: checked against the package: {pc}")
    check("included_parts" not in pc, f"{name}: nothing left riding on GL")
    check(d["coverages"]["liquor_liability"].get("carved_from") == "general_liability"
          and "premium_check" not in d["coverages"]["liquor_liability"], f"{name}: liquor is taken out of GL, not matched on its own")
    check(not any(w.startswith("REVIEW REQUIRED") for w in d["warnings"]), f"{name}: no review flag: {d['warnings']}")

d = run({"general_liability": gl(69202, 74088.75), "epli": {"carrier": SL, "premium": 3874, "total_premium": 3874},
         "cyber": {"carrier": SL, "premium": 98, "total_premium": 98}}, SL_TEXT)
check(fig(d, "general_liability") == (63106.0, 4583.78, 67689.78), f"Dec 21 runs with cyber as its own line: {fig(d, 'general_liability')}")
check(adds_to(d, "general_liability", "liquor_liability", "epli", "cyber") == 78060.75, "GL + liquor + EPLI + cyber = Total Package Cost")
check(d["coverages"]["cyber"].get("carved_from") == "general_liability", "cyber is taken out of GL")

# The same package from a carrier with no split rule: the liquor part has no line, so it stays on
# GL and the review note says where it is.
ACME = "Acme Specialty Insurance Company"
ACME_TEXT = SL_TEXT.replace("SOUTHLAKE SPECIALTY INSURANCE COMPANY", "ACME SPECIALTY INSURANCE COMPANY")
for name, (p, t) in {"package on the GL line": (73174, 78060.75), "GL part only": (67078, 70411.77)}.items():
    d = run({"general_liability": gl(p, t, ACME)}, ACME_TEXT)
    check(fig(d, "general_liability") == (73174.0, 4886.75, 78060.75), f"{name}: GL carries the package: {fig(d, 'general_liability')}")
    check("liquor_liability" not in d["coverages"] and "epli" not in d["coverages"], f"{name}: no line is invented for another carrier")
    pc = d["coverages"]["general_liability"]["premium_check"]
    check(pc.get("included_parts") == [{"label": "Liquor Liability", "premium": 6096.0, "total_premium": 6398.97}], f"{name}: {pc.get('included_parts')}")
    notes = [w for w in d["warnings"] if w.startswith("Premium check")]
    check(len(notes) == 1 and "includes the Liquor Liability part ($6,096.00 premium, $6,398.97 with its fee and tax)" in notes[0]
          and "take its total off General Liability" in notes[0], f"{name}: the note says where the liquor part is: {notes}")

# ── the liquor part as its own line ──────────────────────────────────────────────────────────
OWN = {
    "premium and all-in total": {"carrier": SL, "premium": 6096, "total_premium": 6398.97},
    "premium only": {"carrier": SL, "premium": 6096, "total_premium": 6096},
    "all-in total given as the premium": {"carrier": SL, "premium": 6398.97, "total_premium": 6398.97},
    "no carrier on the line": {"carrier": "", "premium": 6096, "total_premium": 6096},
}
for name, liquor in OWN.items():
    d = run({"general_liability": dict(gl(63204, 66537.77), carrier_admitted=False, am_best_rating="A- VIII"),
             "liquor_liability": dict(liquor)}, SL_TEXT)
    check(fig(d, "liquor_liability") == (6096.0, 302.97, 6398.97), f"{name}: liquor at its own printed figures: {fig(d, 'liquor_liability')}")
    check(fig(d, "general_liability") == (63204.0, 4583.78, 67787.78), f"{name}: GL keeps the broker fee: {fig(d, 'general_liability')}")
    check(adds_to(d, "general_liability", "liquor_liability", "epli") == 78060.75, f"{name}: the three lines add up to Total Package Cost")
    lq = d["coverages"]["liquor_liability"]
    check(lq.get("carved_from") == "general_liability" and lq.get("carrier") == SL, f"{name}: a part of the Southlake quote: {lq.get('carrier')!r}")
    check("included_parts" not in d["coverages"]["general_liability"]["premium_check"], f"{name}: nothing left riding on GL")
    check(not any("includes the Liquor" in w for w in d["warnings"]), f"{name}: no 'includes' sentence")
check(lq.get("carrier_admitted") is False and lq.get("am_best_rating") == "A- VIII", "a line with no carrier takes the quote's carrier details")

# ── what must not move ───────────────────────────────────────────────────────────────────────
d = run({"general_liability": gl(63204, 67787.77)}, SL_GL_ONLY)
check(fig(d, "general_liability") == (63204.0, 4583.77, 67787.77) and adds_to(d, "general_liability", "epli") == 71661.77,
      f"Southlake quote with no liquor part: broker fee kept, as before: {fig(d, 'general_liability')}")
check("included_parts" not in d["coverages"]["general_liability"]["premium_check"], "no parts to report")

d = run({"general_liability": gl(69300, 74186.75), "property": {"carrier": SL, "premium": 4000, "total_premium": 4200}}, SL_WITH_PROPERTY)
check(d["coverages"]["general_liability"]["premium_check"]["mode"] == "package carve-out"
      and fig(d, "property") == (4000, None, 4200), "a package with a property part keeps the model's allocation")
flags = [w for w in d["warnings"] if w.startswith("REVIEW REQUIRED")]
check(len(flags) == 1 and "$82,259.55" in flags[0] and "$3,872.80 less" in flags[0], f"and is flagged when its lines come up short: {flags}")

d = run({"general_liability": gl(63204, 66537.77)}, SL_LIQUOR_OPTIONAL)
check(fig(d, "general_liability") == (63204.0, 3333.77, 66537.77), f"a liquor part printed as optional is not put on GL: {fig(d, 'general_liability')}")
check(any(w.startswith("REVIEW REQUIRED") and "$7,648.98 less" in w for w in d["warnings"]), "but the shortfall is flagged")

d = run({"general_liability": gl(63204, 66537.77),
         "liquor_liability": {"carrier": "Mount Vernon Fire Insurance Company", "premium": 7456, "total_premium": 7804.24}}, SL_TEXT)
check(fig(d, "liquor_liability") == (7456, None, 7804.24) and "carved_from" not in d["coverages"]["liquor_liability"],
      "a liquor quote from another carrier is not touched")
check(fig(d, "general_liability") == (63204.0, 3333.77, 66537.77), "and GL stays on its own part")
check(any(w.startswith("REVIEW REQUIRED") and "$78,060.75" in w for w in d["warnings"]), "with the package total flagged")

d = run({"general_liability": gl(113338, 119974.32, "Berkley Assurance Company"),
         "epli": {"carrier": "Berkley Assurance Company", "premium": 2255, "total_premium": 2255}}, BERKLEY)
check(fig(d, "general_liability") == (111208.0, 6636.32, 117844.32) and adds_to(d, "general_liability", "epli") == 120099.32,
      f"Berkley (Jasmin Hospitality): GL $117,844.32 + EPLI $2,255 = $120,099.32: {fig(d, 'general_liability')}")
check(not any(w.startswith("REVIEW REQUIRED") for w in d["warnings"]), "no flag on a quote that is not a package")

# ── wiring ───────────────────────────────────────────────────────────────────────────────────
src = open(os.path.join(ROOT, "proposal_extractor.py"), encoding="utf-8").read()
check(src.count("from premium_reconcile import run_premium_pass") == 2, "both extraction paths still run the check")
web = open(os.path.join(ROOT, "templates", "proposal_web.html"), encoding="utf-8").read()
check("cov.carved_from && covs[cov.carved_from]" in web, "removing a taken-out line on the review screen still hands its premium back")

print(f"premium_reconcile_test: {PASS} checks passed")
