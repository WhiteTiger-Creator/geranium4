"""
Canonical dataset and calculation chain for the Ellingham Vance FY2026
multistate apportionment and nexus study.

The state rule table is an input file, not tax law recalled from memory: the
exercise is to apply the table the firm has assembled, so the task is entirely
self-contained.
"""
FIRM   = "Ellingham Vance Consulting, LLC"
FY     = 2026
DOMICILE = "OH"
APPORTIONABLE_INCOME = 4_186_500      # from the federal return, agreed with the audit team

# ---------------------------------------------------------------- states ----
# code: (name, formula, sourcing, throwback, economic nexus sales threshold,
#        payroll/property nexus?, tax rate)
#   formula  : "SS" single sales factor
#              "3F" three factor, equally weighted
#              "3D" three factor, sales double weighted
#   sourcing : "MKT" market based, to where the client receives the benefit
#              "COP" cost of performance, to where the work was performed
STATES = {
 "OH": ("Ohio",          "SS", "MKT", False,   500_000, True, 0.0000),  # gross receipts regime
 "IL": ("Illinois",      "SS", "MKT", False,   500_000, True, 0.0950),
 "CA": ("California",    "SS", "MKT", False,   690_000, True, 0.0884),
 "NY": ("New York",      "SS", "MKT", False, 1_138_000, True, 0.0725),
 "PA": ("Pennsylvania",  "SS", "COP", False,   500_000, True, 0.0799),
 "MA": ("Massachusetts", "3D", "COP", False,   500_000, True, 0.0800),
 "MI": ("Michigan",      "3F", "MKT", True,    350_000, True, 0.0600),
 "GA": ("Georgia",       "SS", "MKT", False,   750_000, True, 0.0539),
 "NC": ("North Carolina","SS", "MKT", False, 1_250_000, True, 0.0250),
}
OHIO_NOTE = ("Ohio taxes gross receipts under a separate commercial activity regime and imposes no "
             "entity level income tax on the firm. It is included in the factors because it is the "
             "domicile and the throwback origin, but it carries no income tax computation.")

# ----------------------------------------------------------- engagements ---
# (id, client, client state = where the benefit is received, {state performed: share}, fee)
ENGAGEMENTS = [
 ("E-2601","Rockhaven Dairy Cooperative",     "OH",{"OH":1.0},                 812_400),
 ("E-2602","Sandhill Freight Systems",        "IL",{"IL":1.0},                 646_900),
 ("E-2603","Vantage Ridge Hospital Network",  "CA",{"OH":0.65,"CA":0.35},    2_318_700),
 ("E-2604","Bellwether Grain Exchange",       "IL",{"OH":1.0},                 934_200),
 ("E-2605","Kittredge Marine Terminals",      "NY",{"NY":1.0},               1_476_300),
 ("E-2606","Alderbrook Utilities Authority",  "PA",{"PA":0.80,"OH":0.20},    1_128_500),
 ("E-2607","Quarry Point Aggregates",         "MI",{"MI":1.0},                 418_600),
 ("E-2608","Fenwick Orthopedic Group",        "MA",{"MA":1.0},                 692_800),
 ("E-2609","Turnstone Bancorp","OH",{"OH":1.0},                 883_100),
 ("E-2610","Hollingsworth Paper Mills",       "GA",{"GA":0.55,"OH":0.45},      764_500),
 ("E-2611","Cormorant Energy Partners",       "TX",{"OH":1.0},               1_284_900),
 ("E-2612","Pelham Ridge School District",    "OH",{"OH":1.0},                 296_400),
 ("E-2613","Larkspur Biologics",              "CA",{"CA":1.0},                 1_042_600),
 ("E-2614","Ironwood Casting Works",          "MI",{"OH":0.70,"MI":0.30},      587_300),
 ("E-2615","Marbury Insurance Exchange","NY",{"PA":1.0},                 731_800),
 ("E-2616","Sable Creek Waterworks",          "IL",{"IL":0.60,"OH":0.40},      512_900),
 ("E-2617","Deerfield Grocers Alliance","IN",{"MI":1.0},                 468_200),
 ("E-2618","Whitcomb Rail Services",          "PA",{"OH":1.0},                 926_700),
 ("E-2619","Stonebridge Senior Living",       "MA",{"OH":0.50,"MA":0.50},      634_100),
 ("E-2620","Ashford Point Refining",          "TX",{"TX":1.0},                 398_500),
 ("E-2621","Coldwater Specialty Chemicals",   "NC",{"NC":1.0},                 615_400),
 ("E-2622","Merritt Hollow Timber",           "GA",{"OH":1.0},                 342_700),
 ("E-2623","Vireo Health Plans",              "CA",{"OH":0.75,"CA":0.25},      879_600),
 ("E-2624","Ledgewood Municipal Power",       "OH",{"OH":1.0},                 723_500),
 ("E-2625","Harrowgate Logistics",            "IL",{"IL":1.0},                 456_800),
 ("E-2626","Pinnacle Vale Resorts","NV",{"MI":1.0},                 287_900),
 ("E-2627","Thistledown Foods",               "MI",{"MI":1.0},                 372_400),
 ("E-2628","Calvert Shoals Port Authority",   "NY",{"NY":0.85,"OH":0.15},    1_193_600),
 ("E-2629","Broadmoor Textile Group",         "NC",{"OH":1.0},                 528_300),
 ("E-2630","Kingsley Aerospace Fasteners",    "PA",{"PA":1.0},                 841_200),
 ("E-2631","Ember Lane Retail Trust",         "GA",{"GA":1.0},                 694_800),
 ("E-2632","Sutton Marsh Conservancy",        "MA",{"MA":1.0},                 218_600),
 ("E-2633","Falconer Precision Tooling",      "MI",{"OH":1.0},                 305_700),
 ("E-2634","Rowan Gate Pharmaceuticals",      "CA",{"CA":0.90,"OH":0.10},    1_367_400),
 ("E-2635","Tanner Bluff Community Bank",     "OH",{"OH":1.0},                 189_300),
 ("E-2636","Weatherby Steel Supply","IL",{"MA":1.0},                 573_900),
 ("E-2637","Norwich Bend Medical Center",     "NY",{"NY":1.0},                 962_100),
 ("E-2638","Pallister Waste Solutions",       "PA",{"OH":0.60,"PA":0.40},      487_600),
 ("E-2639","Grantham Ridge Vineyards",        "CA",{"CA":1.0},                 154_800),
 ("E-2640","Sextant Marine Insurance",        "MA",{"OH":1.0},                 741_300),
]

# ------------------------------------------------------------- employees ---
# (id, name, primary work state, payroll)  -- payroll is wages as reported on the state returns
EMPLOYEES = [
 ("P-101","D. Ashworth",   "OH", 214_600), ("P-102","M. Kerrigan",  "OH", 186_300),
 ("P-103","S. V. Duyne",   "OH", 171_900), ("P-104","T. Okafor",    "OH", 168_400),
 ("P-105","L. Brennan",    "OH", 155_200), ("P-106","J. Mireles",   "OH", 149_700),
 ("P-107","A. Considine",  "OH", 143_800), ("P-108","R. Palmquist", "OH", 138_500),
 ("P-109","K. Ellingham",  "OH", 132_600), ("P-110","N. Achebe",    "OH", 128_900),
 ("P-111","B. Sorensen",   "OH", 124_300), ("P-112","H. Marchetti", "OH", 119_800),
 ("P-113","C. Whitfield",  "OH", 116_400), ("P-114","E. Nakamura",  "OH", 112_700),
 ("P-115","G. Rasmussen",  "OH", 108_200), ("P-116","P. Dhillon",   "OH", 104_600),
 ("P-117","V. Castellano", "IL", 172_400), ("P-118","W. Ferrante",  "IL", 148_900),
 ("P-119","Y. Bergstrom",  "IL", 131_500), ("P-120","F. Adeyemi",   "IL", 118_300),
 ("P-121","O. Lindqvist",  "CA", 196_800), ("P-122","Q. Sandoval",  "CA", 163_400),
 ("P-123","I. Thorne",     "CA", 142_700), ("P-124","Z. Mbeki",     "NY", 188_500),
 ("P-125","U. Petrov",     "NY", 154_200), ("P-126","X. Halloran",  "PA", 137_600),
 ("P-127","D. Ravenscroft","PA", 121_400), ("P-128","M. Sinclair",  "MA", 159_300),
 ("P-129","T. Okonjo",     "MA", 128_700), ("P-130","L. Vasquez",   "MI",  96_400),
 ("P-131","J. Ainsworth",  "GA", 113_800), ("P-132","A. Pemberton", "GA",  98_600),
 ("P-133","R. Kowalczyk",  "OH", 106_200), ("P-134","K. Deveraux",  "CO", 141_900),
 ("P-135","N. Fairbanks",  "CO",  97_500),
]

# -------------------------------------------------------------- property ---
# (state, description, average value of real and tangible personal property)
PROPERTY = [
 ("OH","Columbus headquarters, owned",             3_842_600),
 ("OH","Cleveland satellite office, leased",         418_900),
 ("IL","Chicago office, leased",                     672_400),
 ("CA","Sacramento office, leased",                  548_300),
 ("NY","Albany office, leased",                      611_700),
 ("PA","Harrisburg office, leased",                  296_500),
 ("MA","Worcester office, leased",                   341_800),
 ("GA","Macon office, leased",                       187_200),
]
LEASE_CAPITALIZATION = 8      # leased property is valued at eight times annual rent


# ====================================================== de-rounding ========
def _fnv(s):
    h = 2166136261
    for ch in s:
        h = ((h ^ ord(ch)) * 16777619) & 0xFFFFFFFF
    return h


ENGAGEMENTS = [(e, c, cs, perf, f + ((_fnv(e) % 199) - 99))
               for e, c, cs, perf, f in ENGAGEMENTS]
EMPLOYEES = [(i, n, s, p + ((_fnv(i) % 97) - 48)) for i, n, s, p in EMPLOYEES]
PROPERTY = [(s, d, v + ((_fnv(d) % 401) - 200)) for s, d, v in PROPERTY]


# ====================================================== calculations =======
def everywhere_sales():
    return sum(e[4] for e in ENGAGEMENTS)


def payroll_by_state():
    d = {}
    for _, _, st, pay in EMPLOYEES:
        d[st] = d.get(st, 0) + pay
    return d


def property_by_state():
    d = {}
    for st, _, val in PROPERTY:
        d[st] = d.get(st, 0) + val
    return d


def sourced_receipts(state):
    """Receipts in this state's numerator under this state's OWN sourcing rule."""
    _, _, sourcing, _, _, _, _ = STATES[state]
    tot = 0.0
    for _, _, client_state, performed, fee in ENGAGEMENTS:
        if sourcing == "MKT":
            if client_state == state:
                tot += fee
        else:                                   # cost of performance
            tot += fee * performed.get(state, 0.0)
    return tot


def has_nexus(state):
    """Payroll or property in the state, or receipts at or above the threshold."""
    _, _, _, _, threshold, _, _ = STATES[state]
    return (payroll_by_state().get(state, 0) > 0
            or property_by_state().get(state, 0) > 0
            or sourced_receipts(state) >= threshold)


def taxable_states():
    return [s for s in STATES if has_nexus(s)]


def thrown_back(state):
    """Receipts performed in this state whose destination state is one where the
    firm is not taxable, added to this state's numerator where the rule applies."""
    if not STATES[state][3]:
        return 0.0
    taxable = set(taxable_states())
    tot = 0.0
    for _, _, client_state, performed, fee in ENGAGEMENTS:
        if client_state not in taxable:
            tot += fee * performed.get(state, 0.0)
    return tot


def sales_numerator(state):
    return sourced_receipts(state) + thrown_back(state)


def factors(state):
    """Sales, payroll and property factors for the state."""
    ev = everywhere_sales()
    pay_all = sum(payroll_by_state().values())
    prop_all = sum(property_by_state().values())
    return {
        "sales":    sales_numerator(state) / ev,
        "payroll":  payroll_by_state().get(state, 0) / pay_all,
        "property": property_by_state().get(state, 0) / prop_all,
    }


def apportionment(state):
    f = factors(state)
    formula = STATES[state][1]
    if formula == "SS":
        return f["sales"]
    if formula == "3F":
        return (f["sales"] + f["payroll"] + f["property"]) / 3.0
    if formula == "3D":
        return (2 * f["sales"] + f["payroll"] + f["property"]) / 4.0
    raise ValueError(formula)


def state_tax(state):
    rate = STATES[state][6]
    return apportionment(state) * APPORTIONABLE_INCOME * rate


def unclaimed_receipts():
    """Receipts that fall into no state's numerator once every rule is applied."""
    claimed = 0.0
    for st in taxable_states():
        claimed += sales_numerator(st)
    return everywhere_sales() - claimed


def payroll_without_rule_row():
    """States where the firm pays wages but which the rule table does not cover."""
    return {s: v for s, v in payroll_by_state().items() if s not in STATES}


def ordinary_claim(engagement):
    """Amount of this fee that reaches some taxable state's numerator, before throwback."""
    _, _, client_state, performed, fee = engagement
    tot = 0.0
    for s in taxable_states():
        if STATES[s][2] == "MKT":
            if client_state == s:
                tot += fee
        else:
            tot += fee * performed.get(s, 0.0)
    return tot


def duplication():
    """Receipts that reach more than one numerator, measured as the excess over the fee."""
    return sum(max(0.0, ordinary_claim(e) - e[4]) for e in ENGAGEMENTS)


def gross_gap():
    """Receipts no taxable state reaches under ordinary sourcing."""
    return sum(max(0.0, e[4] - ordinary_claim(e)) for e in ENGAGEMENTS)


def total_thrown_back():
    return sum(thrown_back(s) for s in STATES)


def net_gap():
    return gross_gap() - total_thrown_back()
