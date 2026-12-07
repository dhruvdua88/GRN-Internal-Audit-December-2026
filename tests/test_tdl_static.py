"""Static checks of the Tally TDL files in tally\\ (Tally itself cannot be run from the tests).

For every .tdl: each definition exists exactly once; every name a definition refers to exists (forms, parts,
lines, fields, collections, reports, functions, variables, @@formulas, filters); IF / WHILE blocks balance;
CALLs pass the number of parameters the function declares; a line repeated over a collection only prints
methods that the collection computes. TDL names ignore case and spaces, and so do these checks.
Run on its own for a listing:  python tests/test_tdl_static.py [file.tdl]"""
import re
import sys
from pathlib import Path

import pytest

TDL_DIR = Path(__file__).resolve().parents[1] / "tally"
TDLS = sorted(TDL_DIR.glob("*.tdl"))

# definitions that come with Tally and are used, not defined, by our files
BUILTIN_FIELDS = {"shortprompt", "namefield", "logicalfield"}
BUILTIN_COLLECTIONS = {"listofgroups", "listofledgers",
                       "billallocations", "allledgerentries"}   # sub-collections of a voucher / ledger line
BUILTIN_FORMULAS = {"locquit"}
SYSTEM_VARIABLES = {"svfromdate", "svtodate", "svcurrentcompany", "svexportformat", "svexportlocation",
                    "svprintfilename", "svopenfileafterexport"}
DEFINED_ONCE = ("collection", "report", "form", "part", "line", "field", "function", "variable")


def norm(name: str) -> str:
    return re.sub(r"\s+", "", name).lower()


def names(text: str) -> list[str]:
    return [norm(x) for x in text.split(",") if x.strip()]


def strip_comment(line: str) -> str:
    """Cut a ';;' comment, but not a ';;' inside a quoted string."""
    out, quoted, i = [], False, 0
    while i < len(line):
        c = line[i]
        if c == '"':
            quoted = not quoted
        elif c == ";" and not quoted and line[i:i + 2] == ";;":
            break
        out.append(c)
        i += 1
    return "".join(out).rstrip()


def parse(path: Path):
    """-> list of (type, name, [(line_no, text)]) in file order; '+' continuation lines are joined."""
    defs, cur = [], None
    for no, raw in enumerate(path.read_text(encoding="ascii").splitlines(), 1):
        line = strip_comment(raw)
        if not line.strip():
            continue
        m = re.match(r"\s*\[\s*(#?)\s*([A-Za-z ]+?)\s*:\s*(.+?)\s*\]\s*$", line)
        if m:
            cur = (("#" if m.group(1) else "") + norm(m.group(2)), norm(m.group(3)), [])
            defs.append(cur)
        elif cur is not None:
            body = cur[2]
            if body and body[-1][1].rstrip().endswith("+"):
                body[-1] = (body[-1][0], body[-1][1].rstrip()[:-1] + " " + line.strip())
            else:
                body.append((no, line.strip()))
    return defs


def attr(text: str):
    """'Key : value' -> (key, value); the key of a function statement is its label."""
    k, _, v = text.partition(":")
    return norm(k), v.strip()


def check(path: Path) -> list[str]:
    defs = parse(path)
    errs = []
    by = {t: {} for t in DEFINED_ONCE}
    formulas, sysvars = {}, set()
    for t, n, body in defs:
        if t in by:
            if n in by[t]:
                errs.append(f"{t} '{n}' is defined more than once")
            by[t][n] = body
        elif t == "system" and n in ("formula", "formulae"):
            for no, tx in body:
                k, v = attr(tx)
                if k in formulas:
                    errs.append(f"line {no}: formula '{k}' is defined more than once")
                formulas[k] = v
        elif t == "system" and n == "variable":
            sysvars |= {attr(tx)[0] for _, tx in body}
        elif t == "system" and n == "udf":
            pass
        elif t != "#menu":
            errs.append(f"unexpected definition [{t}: {n}]")

    def need(kind, name, where, extra=()):
        if name not in by[kind] and name not in extra:
            errs.append(f"{where}: {kind} '{name}' is not defined")

    used = {t: set() for t in DEFINED_ONCE}
    used_formulas = set()
    computes = {}          # collection -> set of computed method names (None = not a pure Compute collection)
    members = {}           # union collection -> data collections
    part_totals = set()
    repeats = []           # (line, collection, where)

    def scan_expr(text, where, locals_=()):
        for f in re.findall(r"@@\s*([A-Za-z_][A-Za-z0-9_]*)", text):
            used_formulas.add(norm(f))
            if norm(f) not in formulas and norm(f) not in BUILTIN_FORMULAS:
                errs.append(f"{where}: formula @@{f} is not defined")
        for v in re.findall(r"##\s*([A-Za-z_][A-Za-z0-9_]*)", text):
            v = norm(v)
            used["variable"].add(v)
            if v not in by["variable"] and v not in SYSTEM_VARIABLES and v not in locals_:
                errs.append(f"{where}: variable ##{v} is not defined")
        for c in re.findall(r"\$\$NumItems\s*:\s*([A-Za-z_][A-Za-z0-9_]*)", text, flags=re.I):
            used["collection"].add(norm(c))
            need("collection", norm(c), where, BUILTIN_COLLECTIONS)
        for f in re.findall(r"\$\$Total\s*:\s*([A-Za-z_][A-Za-z0-9_]*)", text, flags=re.I):
            need("field", norm(f), where)
            if norm(f) not in part_totals:
                errs.append(f"{where}: $$Total:{f} but no Part has it in 'Total'")

    for t, n, body in defs:                                  # parts first: $$Total needs the Total lists
        if t == "part":
            for no, tx in body:
                k, v = attr(tx)
                if k == "total":
                    part_totals |= set(names(v))

    for t, n, body in defs:
        for no, tx in body:
            k, v = attr(tx)
            w = f"line {no} [{t}: {n}]"
            if t == "#menu":
                m = re.search(r":\s*Call\s*:\s*(.+)$", tx, flags=re.I)
                if m:
                    used["function"].add(norm(m.group(1)))
                    need("function", norm(m.group(1)), w)
                scan_expr(tx, w)
            elif t == "report" and k == "form":
                used["form"] |= set(names(v))
                [need("form", x, w) for x in names(v)]
            elif t == "form" and k in ("part", "parts"):
                used["part"] |= set(names(v))
                [need("part", x, w) for x in names(v)]
            elif t == "part" and k in ("line", "lines"):
                used["line"] |= set(names(v))
                [need("line", x, w) for x in names(v)]
            elif t == "part" and k == "repeat":
                ln, _, coll = v.partition(":")
                need("line", norm(ln), w)
                need("collection", norm(coll), w)
                used["collection"].add(norm(coll))
                repeats.append((norm(ln), norm(coll), w))
            elif t == "part" and k == "total":
                [need("field", x, w) for x in names(v)]
            elif t == "line" and k in ("field", "fields"):
                used["field"] |= set(names(v))
                [need("field", x, w) for x in names(v)]
            elif t == "field":
                if k == "use":
                    used["field"].add(norm(v))
                    need("field", norm(v), w, BUILTIN_FIELDS)
                elif k == "table":
                    for x in names(v):
                        used["collection"].add(x)
                        need("collection", x, w, BUILTIN_COLLECTIONS)
                elif k == "modifies":
                    used["variable"].add(norm(v))
                    need("variable", norm(v), w)
                else:
                    scan_expr(v, w)
            elif t == "collection":
                if k == "sourcecollection":
                    used["collection"].add(norm(v))
                    need("collection", norm(v), w)
                elif k in ("collection", "collections"):
                    data, _, loop = v.partition(":")
                    members[n] = names(data)
                    for x in names(data) + names(loop):
                        used["collection"].add(x)
                        need("collection", x, w)
                elif k == "use":
                    used["collection"].add(norm(v))
                    need("collection", norm(v), w)
                elif k in ("filter", "filters"):
                    for x in names(v):
                        used_formulas.add(x)
                        if x not in formulas:
                            errs.append(f"{w}: filter '{x}' is not a [System: Formula]")
                elif k == "compute":
                    computes.setdefault(n, set()).add(norm(v.partition(":")[0]))
                    scan_expr(v, w)
                else:
                    scan_expr(v, w)
            elif t == "function":
                pass                                          # below
            elif t in ("report", "form", "part", "line", "variable"):
                scan_expr(v, w)
    for k, v in formulas.items():
        scan_expr(v, f"formula {k}")

    # functions: locals, blocks, calls
    params = {n: sum(1 for _, tx in body if attr(tx)[0] == "parameter") for n, body in by["function"].items()}
    for n, body in by["function"].items():
        locals_ = {norm(attr(tx)[1].split(":")[0]) for _, tx in body if attr(tx)[0] in ("parameter", "variable")}
        stack, labels = [], set()
        for no, tx in body:
            k, v = attr(tx)
            w = f"line {no} [function: {n}]"
            if k in ("parameter", "variable", "returns", "localformula"):
                continue
            if k in labels:
                errs.append(f"{w}: label '{k}' is used twice")
            labels.add(k)
            action, _, rest = v.partition(":")
            action, rest = norm(action), rest.strip()
            if action in ("if", "while"):
                stack.append(action)
            elif action == "else":
                if not stack or stack[-1] != "if":
                    errs.append(f"{w}: ELSE outside IF")
            elif action in ("endif", "endwhile"):
                if not stack or stack.pop() != action[3:]:
                    errs.append(f"{w}: {action.upper()} without its opening")
            elif action == "export":
                r = norm(rest.split(":")[0])
                used["report"].add(r)
                need("report", r, w)
            elif action == "modifyvariable":
                used["report"].add(norm(rest))
                need("report", norm(rest), w)
            elif action == "call":
                parts = [x.strip() for x in rest.split(" : ")]
                f = norm(parts[0])
                used["function"].add(f)
                need("function", f, w)
                if f in params and len(parts) - 1 != params[f]:
                    errs.append(f"{w}: CALL {parts[0]} passes {len(parts) - 1} values, the function has {params[f]} parameters")
            elif action == "set":
                target = norm(rest.split(":")[0])
                used["variable"].add(target)
                if target not in by["variable"] and target not in SYSTEM_VARIABLES and target not in locals_:
                    errs.append(f"{w}: SET of '{target}', which is not a variable")
            elif action not in ("return", "msgbox"):
                errs.append(f"{w}: action '{action}' is not one this check knows")
            scan_expr(v, w, locals_)
        if stack:
            errs.append(f"[function: {n}]: {len(stack)} block(s) not closed ({', '.join(stack)})")

    # a line repeated over a collection may only print methods the collection computes
    def computed(coll, seen=()):
        if coll in members and coll not in seen:
            sets = [computed(m, seen + (coll,)) for m in members[coll]]
            return set.intersection(*sets) if sets and all(s is not None for s in sets) else None
        return computes.get(coll)

    for ln, coll, w in repeats:
        have = computed(coll)
        if have is None:
            errs.append(f"{w}: collection '{coll}' computes nothing")
            continue
        todo, seen = list(names(",".join(v for _, tx in by["line"].get(ln, []) for k, v in [attr(tx)]
                                         if k in ("field", "fields")))), set()
        while todo:
            f = todo.pop()
            if f in seen or f not in by["field"]:
                continue
            seen.add(f)
            for no, tx in by["field"][f]:
                k, v = attr(tx)
                if k == "setas":
                    # "$Parent:Ledger:<name>" reads a master by name, not the repeated object: left out
                    for meth in re.findall(r"(?<![\$A-Za-z0-9_.])\$([A-Za-z_][A-Za-z0-9_]*)\b"
                                           r"(?!\s*:\s*(?:Ledger|Group|Company)\s*:)", v):
                        if norm(meth) not in have:
                            errs.append(f"line {no} [field: {f}] prints ${meth}, which collection '{coll}' "
                                        f"does not compute")

    # nothing left unused (a definition nobody refers to is usually a typo in the reference)
    for t in ("collection", "form", "part", "line", "field", "function", "report", "variable"):
        for n in by[t]:
            if n not in used[t] and not (t == "report" and n in used["form"]):
                errs.append(f"{t} '{n}' is defined but never used")
    for f in formulas:
        if f not in used_formulas:
            errs.append(f"formula '{f}' is defined but never used")
    for v in sysvars:
        need("variable", v, "[System: Variable]")
    # a [Variable:] is only created when [System: Variable] lists it (or a report / function declares it
    # as its own); otherwise Tally stops the function with "Variable '...' could not be found!"
    declared = set()
    for t, n, body in defs:
        if t in ("report", "function"):
            declared |= {norm(attr(tx)[1].split(":")[0]) for _, tx in body if attr(tx)[0] in ("variable", "variables")}
    for n in by["variable"]:
        if n not in sysvars and n not in declared:
            errs.append(f"variable '{n}' is not in [System: Variable], so Tally never creates it")
    return errs


@pytest.mark.parametrize("tdl", TDLS, ids=[p.name for p in TDLS])
def test_tdl_is_consistent(tdl):
    errs = check(tdl)
    # final v15.1 is kept as it is loaded in Tally: two formulas it no longer needs are tolerated there
    if "Final_v15" in tdl.name:
        errs = [e for e in errs if "is defined but never used" not in e]
    assert not errs, "\n".join(errs)


def test_fast_tdl_keeps_the_layouts_the_readers_expect():
    """Same Layout names and CONTROL keys as final v15.1, so tally_engine / bills2xl / billreport read it."""
    fast = (TDL_DIR / "DDCO_Tally_Exports_Fast_v16.tdl").read_text(encoding="ascii")
    old = (TDL_DIR / "DDCO_Tally_Exports_Final_v15.tdl").read_text(encoding="ascii")

    def line_fields(text):
        d = {(t, n): body for t, n, body in parse_text(text)}
        return {n: [x for _, tx in body for k, v in [attr(tx)] if k in ("field", "fields") for x in names(v)]
                for (t, n), body in d.items() if t == "line"}

    def setas(text):
        return {n: [v for _, tx in body for k, v in [attr(tx)] if k == "setas"]
                for t, n, body in parse_text(text) if t == "field"}

    lf_new, lf_old, sa_new, sa_old = line_fields(fast), line_fields(old), setas(fast), setas(old)
    for line in ("ddcodaybookrow", "ddcodaybookurow", "ddcoledrow", "ddcbopenrow", "ddcbhistrow",
                 "ddcodaybooktrailer", "ddcodaybookutrailer", "ddcoledtrailer", "ddcbopentrailer",
                 "ddcbhisttrailer", "ddcbhisttrailerl", "ddcbopbillstrailer"):
        assert lf_new[line] == lf_old[line], line                      # same columns, same order
        for f in lf_new[line]:
            if f in ("ddcot2n", "ddcout2n"):                           # voucher count: now a fixed 0
                assert sa_new[f] == ["0"]
            elif f in ("ddcopfrom", "ddcbfrom", "ddcopto", "ddcbto"):  # v16.1: the file's own period
                assert sa_new[f] == [sa_old[f][0].replace("##SVFromDate", "@@DDCOPerFrom")
                                     .replace("##SVToDate", "@@DDCOPerTo")], f
            else:
                assert sa_new[f] == sa_old[f], f                       # same value in every column
    # the by-ledger history prints the same row and the same CONTROL keys as the other two
    assert [f for f in lf_new["ddcbhisttrailerb"] if f != "ddcbhrowsb"] == \
           [f for f in lf_new["ddcbhisttrailer"] if f != "ddcbhrows"]
    for layout in ('"v14"', '"v14 booking2"', '"bills v7"'):
        assert f"Set as : {layout}" in fast


def parse_text(text: str):
    import tempfile
    with tempfile.TemporaryDirectory() as d:
        p = Path(d) / "x.tdl"
        p.write_text(text, encoding="ascii")
        return parse(p)


if __name__ == "__main__":
    for p in ([Path(a) for a in sys.argv[1:]] or TDLS):
        e = check(p)
        d = parse(p)
        print(f"{p.name}: {len(d)} definitions, {len(e)} problem(s)")
        for x in e:
            print("   ", x)
