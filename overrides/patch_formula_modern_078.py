from pathlib import Path

p = Path("app.py")
s = p.read_text(encoding="utf-8")
marker = "LXC_MODERN_LOOKUP_FUNCTIONS_078"
if marker in s:
    raise SystemExit("Modern lookup functions already applied")
anchor = '            if name == "PRODUCT":'
if anchor not in s:
    raise SystemExit("Formula dispatch anchor missing; apply after patch_formula_extended.py")

block = r'''
            # LXC_MODERN_LOOKUP_FUNCTIONS_078: modern lookup and text functions.
            if name in ("XLOOKUP", "XMATCH"):
                minimum = 3 if name == "XLOOKUP" else 2
                maximum = 6 if name == "XLOOKUP" else 4
                if len(args) < minimum or len(args) > maximum:
                    raise ValueError(name + " arguments")
                # XLOOKUP(value, lookup_array, return_array, ...), while
                # XMATCH(value, lookup_array, match_mode, search_mode).
                # Both functions put lookup_value first and lookup_array second.
                lookup_value = args[0]
                lookup_values = list(flatten([args[1]]))
                return_values = list(flatten([args[2]])) if name == "XLOOKUP" else None
                if return_values is not None and len(return_values) != len(lookup_values):
                    raise ValueError("XLOOKUP array dimensions")
                match_mode = int(numeric(args[4])) if name == "XLOOKUP" and len(args) >= 5 else (int(numeric(args[2])) if name == "XMATCH" and len(args) >= 3 else 0)
                search_mode = int(numeric(args[5])) if name == "XLOOKUP" and len(args) >= 6 else (int(numeric(args[3])) if name == "XMATCH" and len(args) >= 4 else 1)
                if match_mode not in (-1, 0, 1, 2) or search_mode not in (-2, -1, 1, 2):
                    raise ValueError(name + " mode")
                if search_mode in (2, -2):
                    # Binary search is valid only for sorted lookup arrays.
                    # Validate ordering to avoid returning a plausible wrong row.
                    try:
                        ascending = all(lookup_values[i] <= lookup_values[i+1] for i in range(len(lookup_values)-1))
                        descending = all(lookup_values[i] >= lookup_values[i+1] for i in range(len(lookup_values)-1))
                    except TypeError:
                        raise ValueError(name + " binary lookup requires comparable sorted values")
                    if not (ascending if search_mode == 2 else descending):
                        raise ValueError(name + " lookup array is not sorted for binary search")
                indices = range(len(lookup_values)) if search_mode in (1, 2) else range(len(lookup_values)-1, -1, -1)
                exact = []
                candidates = []
                for idx in indices:
                    candidate = lookup_values[idx]
                    try:
                        equal = candidate == lookup_value
                        if isinstance(candidate, str) and isinstance(lookup_value, str):
                            equal = candidate.casefold() == lookup_value.casefold()
                    except Exception:
                        equal = False
                    if equal:
                        exact.append(idx)
                        if search_mode in (1, -1): break
                        continue
                    if match_mode == 2:
                        import fnmatch
                        if fnmatch.fnmatchcase(str(candidate).casefold(), str(lookup_value).casefold()):
                            exact.append(idx)
                            if search_mode in (1, -1): break
                            continue
                    if match_mode in (-1, 1):
                        try:
                            if match_mode == -1 and candidate < lookup_value:
                                candidates.append((candidate, idx))
                            elif match_mode == 1 and candidate > lookup_value:
                                candidates.append((candidate, idx))
                        except TypeError:
                            raise ValueError(name + " mixed lookup types")
                if exact:
                    found = exact[0]
                elif candidates:
                    # Nearest lower (largest lower value) or nearest higher
                    # (smallest higher value), independent of source order.
                    found = (max(candidates, key=lambda item: item[0]) if match_mode == -1
                             else min(candidates, key=lambda item: item[0]))[1]
                else:
                    if name == "XLOOKUP" and len(args) >= 4:
                        not_found = args[3]
                        # In XLOOKUP, the fourth argument is the not-found
                        # value; match/search modes shift to args 4 and 5.
                        return not_found
                    return "#N/A"
                return return_values[found] if return_values is not None else found + 1
            if name == "TEXTJOIN":
                if len(args) < 3:
                    raise ValueError("TEXTJOIN arguments")
                delimiter = "" if args[0] is None else str(args[0])
                ignore_empty = truth(args[1])
                parts = []
                for value in flatten(args[2:]):
                    if value is None or value == "":
                        if ignore_empty:
                            continue
                        parts.append("")
                    elif isinstance(value, bool):
                        parts.append("TRUE" if value else "FALSE")
                    else:
                        parts.append(str(value))
                return delimiter.join(parts)
            if name == "IFNA":
                if len(args) != 2:
                    raise ValueError("IFNA arguments")
                return args[1] if args[0] == "#N/A" else args[0]
            if name == "XOR":
                if not args:
                    raise ValueError("XOR arguments")
                return sum(1 for value in flatten(args) if truth(value)) % 2 == 1
            if name == "CHOOSE":
                if len(args) < 2:
                    raise ValueError("CHOOSE arguments")
                index = int(numeric(args[0]))
                if index < 1 or index >= len(args):
                    raise ValueError("CHOOSE index")
                return args[index]
            if name == "SWITCH":
                if len(args) < 3:
                    raise ValueError("SWITCH arguments")
                value = args[0]
                has_default = len(args) % 2 == 0
                stop = len(args) - 1 if has_default else len(args)
                for index in range(1, stop, 2):
                    if value == args[index]:
                        return args[index + 1]
                return args[-1] if has_default else "#N/A"
'''
s = s.replace(anchor, block + "\n" + anchor, 1)
p.write_text(s, encoding="utf-8")
print("LXC modern lookup/text formula functions installed")
