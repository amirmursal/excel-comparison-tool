"""The plan build text file of one patient: one "Key: value" line per detail.

A detail that is empty, or that the Imagen form does not have (no fields below),
keeps its line with nothing after the colon.
"""

PLAN_BUILD = (
    ("Does Max Apply to Preventative", ("preventative_subject_to_annual_max",)),
    ("Deductible Applies to", ("deductible_applies_to",)),
    ("Waiting Period Applies", ("waiting_periods",)),
    ("Coordination of Benefits", ("coordination_of_benefits",)),
    ("FMX/Pano Shared freq?", ("fmx_pano_shared_freq",)),
    ("Prophy Child Age Limit", ()),
    ("Sealants (D1351) Perm Molars only?", ("perm_molars_only",)),
    ("Fillings Downgrade(D2391)", ("downgrades_posterior_composites",)),
    ("SRP (D4341/D4342) How many quads allowed in one day?", ("quads_allowed_one_day",)),
    ("D4910 combined with D1110?", ("frequency_d4910_d1110",)),
    ("(Gingival Inflammation) D4346 combined with D1110?", ()),
    ("D7953", ("bone_graft_d7953", "bone_graft_d7953_limitations")),
    ("Crowns Downgrade", ("crowns_downgrade",)),
    ("Paid on Prep or Seat Date?", ("paid_at_prep_or_seat",)),
    ("Missing Tooth Clause", ("missing_tooth_clause",)),
    ("Payer ID#", ("payer_id",)),
    ("Ortho Coverage", ("orthodontics_coverage",)),
    ("Payment Frequency", ()),
    ("Date Plan Updated", ()),
    ("Updated By", ()),
)
_PERCENTAGES = ("bone_graft_d7953", "orthodontics_coverage")


def plan_build_text(values):
    lines = []
    for label, keys in PLAN_BUILD:
        found = []
        for key in keys:
            text = " ".join(str(values.get(key) or "").split())
            if key in _PERCENTAGES and text.isdigit():
                text += "%"  # as on the PDF
            if text and text not in found:  # "Not Covered" is in both D7953 fields
                found.append(text)
        lines.append(f"{label}: {', '.join(found)}".rstrip())
    return "\r\n".join(lines) + "\r\n"
