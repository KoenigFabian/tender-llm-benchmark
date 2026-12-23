"""Scoring rules from column «Regel» of the sheet «Kriterien», shared by step 0 and step 2.

A rule lists, from the highest score down, the minimum number of met checkpoints per type
(z = mandatory, e = required, v = level-specific responsibility); ";" separates alternatives.
Example: "10: z1 e2 v1 | 7: z1 e1 v1 ; z1 e2 | 3: z1 ; e1". No match means 0 points.
"""


def parse_rule(text):
    # "10: z1 e2 v1 | 7: z1 e1 v1 ; z1 e2 | 3: z1 ; e1" -> [(10, [{"z":1,"e":2,"v":1}]), ...]
    rule = []
    for part in text.split("|"):
        points, alts = part.split(":")
        rule.append((int(points), [{t[0]: int(t[1:]) for t in alt.split()} for alt in alts.split(";")]))
    return rule


def points_for(rule, met):
    # rule from parse_rule(), met = ids of the met checkpoints, e.g. {"Z1", "E2"}
    count = {k: sum(1 for c in met if c[0].lower() == k) for k in "zev"}
    for points, alternatives in rule:
        if any(all(count[k] >= n for k, n in alt.items()) for alt in alternatives):
            return points
    return 0
