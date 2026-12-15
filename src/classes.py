# SPDX-License-Identifier: AGPL-3.0-only
# Copyright (c) ragardner

from __future__ import annotations

import contextlib
import io
from collections import defaultdict, deque
from collections.abc import Generator
from itertools import chain, islice, repeat
from operator import itemgetter
from typing import Literal

from openpyxl import load_workbook

from .functions import (
    csv_dialect_from_delim,
    csv_str_x_data,
    equalize_sublist_lens,
    get_json_format,
    get_json_from_file,
    json_to_sheet,
    output_kind,
    shift_elements_to_end,
    shift_elements_to_start,
    sort_key,
    to_csv,
    to_json,
    to_xlsx,
    try_write_error_log,
    ws_x_data,
)


class TreeBuilder:
    def check_cn(self, iid: str, h: int, nodes: dict[str, Node]) -> Generator[str]:
        stack = [iid]
        while stack:
            current = stack.pop()
            yield current
            stack.extend(reversed(nodes[current].cn[h]))

    def check_ps(self, iid: str, h: int, nodes: dict[str, Node]) -> Generator[str]:
        current = iid
        while True:
            yield current
            if not nodes[current].ps[h]:
                break
            current = nodes[current].ps[h]

    def build(
        self,
        input_sheet: list[list[str]],
        output_sheet: list[list[str]],
        row_len: int,
        ic: int,
        hiers: list[int],
        nodes: dict[str, Node],
        warnings: list[object] | None = None,
        rns: dict[str, int] | None = None,
        add_warnings: bool = True,
        skip_1st: bool = False,
        compare: bool = False,
        fix_associate: bool = False,
        strip: bool = True,
    ) -> (
        tuple[list[list[str]], dict[str, Node], list[object], dict[str, int]]
        | tuple[list[list[str]], dict[str, Node], list[object]]
        | tuple[list[list[str]], dict[str, Node]]
    ):
        if warnings is None:
            warnings = []
        if rns is None:
            rns = {}
        tally_of_ids = defaultdict(lambda: -1)
        qhsic = sorted(hiers.copy() + [ic])
        qhs = hiers
        for i, r in enumerate(islice(input_sheet, 0 if not skip_1st else 1, len(input_sheet))):
            rn = f"{i + 2}"
            if len(r) < row_len:
                r += list(repeat("", row_len - len(r)))
            if r[ic]:
                for c in qhsic:
                    e = r[c]
                    if strip:
                        if add_warnings:
                            if " " in e:
                                warnings.append(f" - Spaces in row #{rn} column #{c + 1}")
                            if "\n" in e:
                                warnings.append(f" - Newlines in row #{rn} column #{c + 1}")
                            if "\r" in e:
                                warnings.append(f" - Carriage returns in row #{rn} column #{c + 1}")
                            if "\t" in e:
                                warnings.append(f" - Tabs returns in row #{rn} column #{c + 1}")
                        r[c] = "".join(e.strip().split())
                ID = r[ic]
                ik = ID.lower()
                tally_of_ids[ik] += 1
                if tally_of_ids[ik] > 0:
                    if add_warnings:
                        warnings.append(f" - ID ({ID}) renamed due to repeat occurrence at row #{rn}")
                    orig = ID
                    x = 1
                    while ik in tally_of_ids:
                        ID = f"{orig}_DUPLICATED_{x}"
                        ik = ID.lower()
                        x += 1
                    tally_of_ids[ik] += 1
                    r[ic] = ID
                if ik not in nodes:
                    nodes[ik] = Node(ID, hiers)
                for h in qhs:
                    parent = r[h]
                    pk = parent.lower()
                    if ik == pk:
                        if add_warnings:
                            warnings.append(
                                f" - ID ({ID}) same as parent ({parent}). Set parent ({parent}) to none at row #{rn}"
                            )
                        r[h] = ""
                        parent = ""
                        pk = ""
                    elif pk:
                        for ck in chain(self.check_cn(ik, h, nodes), self.check_ps(ik, h, nodes)):
                            if pk == ck:
                                if add_warnings:
                                    warnings.append(
                                        f" - Infinite loop of children avoided by setting "
                                        f"IDs ({ID}) parent ({parent}) to none at row #{rn}"
                                    )
                                r[h] = ""
                                parent = ""
                                pk = ""
                                break
                    if pk:
                        if pk not in nodes:
                            nodes[pk] = Node(parent, hiers)
                        nodes[ik].ps[h] = pk
                        nodes[pk].cn[h].append(ik)
                    else:
                        nodes[ik].ps[h] = ""
                output_sheet.append(r)
            else:
                if add_warnings:
                    warnings.append(f" - Empty ID cell, row #{rn} excluded from sheet")
                continue
        if fix_associate:
            quick_hiers = hiers[1:]
            lh = len(hiers)
            rns = {r[ic].lower(): i for i, r in enumerate(output_sheet)}
            for iid, node in nodes.items():
                if all(p is None for p in node.ps.values()):
                    node.ps = {h: "" if node.cn[h] else None for h in hiers}
                    newrow = ["" for _ in range(row_len)]
                    newrow[ic] = node.name
                    output_sheet.append(newrow)
                    rns[iid] = len(output_sheet) - 1
                    if compare:
                        warnings.append(f" - ID ({node.name}) missing from ID column, new row added")
                tlly = 0
                for k, v in node.cn.items():
                    if not v and not node.ps[k]:
                        node.ps[k] = None
                        tlly += 1
                if tlly == lh:
                    node.ps[hiers[0]] = ""
                    for h in quick_hiers:
                        node.ps[h] = None

            return output_sheet, nodes, warnings, rns
        elif not fix_associate:
            if add_warnings:
                return output_sheet, nodes, warnings
            return output_sheet, nodes

    def gen_next_base_id(self, iid: str, pc: int, nodes: dict[str, Node], pos: int = 0) -> str:
        last_iid = iid
        for i, anc_iid in enumerate(self.check_ps(iid, pc, nodes)):
            if anc_iid:
                last_iid = anc_iid
            else:
                break
            if i >= pos:
                break
        return last_iid

    def gen_pc_base_ids(
        self,
        sheet: list[list[str]],
        nodes: dict[str, Node],
        ic: int,
        pc: int,
        remove_end_ids: int = 0,
    ) -> Generator[str]:
        if not remove_end_ids:
            for row in sheet:
                if row[ic]:
                    iid = row[ic].lower()
                    node = nodes[iid]
                    if node.ps[pc] is not None and not node.cn[pc]:
                        yield iid
        else:
            saved_ids = {}
            for row in sheet:
                if row[ic]:
                    iid = row[ic].lower()
                    node = nodes[iid]
                    if not node.cn[pc]:
                        to_save = self.gen_next_base_id(iid, pc, nodes, remove_end_ids)
                        if to_save in saved_ids:
                            continue
                        if any(ciid in saved_ids for ciid in self.check_cn(to_save, pc, nodes)):
                            continue
                        saved_ids[to_save] = None

            for iid in saved_ids:
                yield_ = True
                for check_iid in saved_ids:
                    if iid == check_iid:
                        continue
                    if any(iid == par_iid for par_iid in self.check_ps(check_iid, pc, nodes)):
                        yield_ = False
                        break
                if yield_:
                    yield iid

    def _flatten_with_end_details(
        self,
        input_sheet: list[list[str]],
        nodes: dict[str, Node],
        ic: int,
        pc: int,
        pc_name: str,
        justify_left: bool,
        reverse: bool,
        remove_end_ids: int,
        ancestor_details: dict[int, str],
        end_details: dict[int, str],
        keep_other_columns: bool,
    ) -> tuple[list[list[str]], list[str]]:
        # Reverse order and justify left together, or neither, park every end
        # ID in the deepest column. The other two switch positions keep each
        # ID at its own depth. End columns are always written in the deepest
        # level. An ID that stops earlier also keeps the ordinary detail
        # columns beside it. With keep_other_columns, an Include Details
        # column that is not in the end list is also written at the deepest
        # level, beside an ID that sits there.
        align_to_deepest = justify_left == reverse
        rns = {r[ic].lower(): rn for rn, r in enumerate(input_sheet) if r[ic]}
        paths: list[list[str]] = []
        self.n_lvls = 1
        for iid in self.gen_pc_base_ids(sheet=input_sheet, nodes=nodes, ic=ic, pc=pc, remove_end_ids=remove_end_ids):
            path = []
            seen = set()
            current = iid
            while current and current not in seen:
                seen.add(current)
                path.append(current)
                parent = nodes[current].ps[pc]
                current = parent if parent else ""
            path.reverse()
            self.n_lvls = max(self.n_lvls, len(path))
            paths.append(path)

        anc_sheet = list(ancestor_details.items())
        end_sheet = list(end_details.items())
        end_set = set(end_details)
        include_only = [(src, name) for src, name in anc_sheet if src not in end_set]

        columns: list[tuple[str, int, int | None]] = []
        headers: list[str] = []
        # End-detail headers drop the level number. A bare name that would
        # match another header in this row keeps the number.
        end_header_slots: list[tuple[int, str, str]] = []
        level_order = range(self.n_lvls - 1, -1, -1) if reverse else range(self.n_lvls)
        deepest_level = self.n_lvls - 1
        for level in level_order:
            if level == deepest_level and keep_other_columns:
                items = list(include_only)
            elif level == deepest_level:
                items = []
            else:
                items = list(anc_sheet)
            if not justify_left:
                items = list(reversed(items))
            pieces: list[tuple[str, int, int | None, str]] = []
            if justify_left:
                pieces.append(("id", level, None, f"{pc_name}_{level}"))
            for src, name in items:
                pieces.append(("det", level, src, f"{name}_{level}"))
            if not justify_left:
                pieces.append(("id", level, None, f"{pc_name}_{level}"))
            for kind, lvl, src, header in pieces:
                columns.append((kind, lvl, src))
                headers.append(header)
        # End columns sit on the outer side of the base column. Sheet order
        # reads outward from that column, so a block on the left is reversed.
        end_block = list(reversed(end_sheet)) if reverse else list(end_sheet)
        end_columns: list[tuple[str, int, int | None]] = []
        end_headers: list[str] = []
        for src, name in end_block:
            end_header_slots.append((len(end_headers), name, f"{name}_{deepest_level}"))
            end_columns.append(("det", deepest_level, src))
            end_headers.append(f"{name}_{deepest_level}")
        if reverse:
            columns = end_columns + columns
            headers = end_headers + headers
        else:
            end_header_slots = [
                (len(headers) + idx, bare, suffixed) for idx, bare, suffixed in end_header_slots
            ]
            columns = columns + end_columns
            headers = headers + end_headers
        taken = set(headers)
        for _idx, _bare, suffixed in end_header_slots:
            taken.discard(suffixed)
        for idx, bare, suffixed in end_header_slots:
            if bare not in taken:
                headers[idx] = bare
                taken.add(bare)
            else:
                taken.add(suffixed)

        rows: list[list[str]] = []
        deepest = self.n_lvls - 1
        for path in paths:
            if align_to_deepest:
                shift = self.n_lvls - len(path)
                level_of = {iid: depth + shift for depth, iid in enumerate(path)}
            else:
                level_of = {iid: depth for depth, iid in enumerate(path)}
            end_iid = path[-1]
            end_level = level_of[end_iid]
            id_at: dict[int, str] = {}
            det_at: dict[tuple[int, int], str] = {}
            for iid, level in level_of.items():
                id_at[level] = nodes[iid].name
                if iid == end_iid and end_level == deepest:
                    if keep_other_columns:
                        row = input_sheet[rns[iid]]
                        for src, _name in include_only:
                            det_at[(level, src)] = row[src]
                    continue
                row = input_sheet[rns[iid]]
                for src, _name in anc_sheet:
                    det_at[(level, src)] = row[src]
            end_row = input_sheet[rns[end_iid]]
            for src, _name in end_sheet:
                det_at[(deepest, src)] = end_row[src]
            rows.append(
                [
                    id_at.get(level, "") if kind == "id" else det_at.get((level, src), "")
                    for kind, level, src in columns
                ]
            )
        return rows, headers

    def build_flattened(
        self,
        input_sheet: list[list[str]],
        output_sheet: list[list[str]],
        nodes: dict[str, Node],
        headers: list[str],
        ic: int,
        pc: int,
        hiers: list[int],
        detail_columns: bool,
        justify_left: bool,
        reverse: bool,
        add_index: bool,
        empty_cells_to_none: bool = False,
        detail_cols_indices: None | list[int] = None,
        remove_end_ids: int = 0,
        end_detail_cols_indices: None | list[int] = None,
        keep_other_columns: bool = True,
    ) -> list[list[str]]:
        output_headers = []
        detail_columns = detail_columns and len(hiers) + 1 < len(headers)
        ic_plus_hiers = {ic} | set(hiers)
        detail_cols_idxs_names = {i: headers[i] for i in [i for i in range(len(headers)) if i not in ic_plus_hiers]}
        if detail_columns and detail_cols_indices is not None:
            detail_cols_idxs_names = {i: v for i, v in detail_cols_idxs_names.items() if i in detail_cols_indices}
        pc_name = headers[pc]
        end_detail_cols_idxs_names = {}
        if detail_columns and end_detail_cols_indices:
            end_set = set(end_detail_cols_indices)
            end_detail_cols_idxs_names = {
                i: headers[i] for i in range(len(headers)) if i not in ic_plus_hiers and i in end_set
            }
        if end_detail_cols_idxs_names:
            output_sheet, output_headers = self._flatten_with_end_details(
                input_sheet=input_sheet,
                nodes=nodes,
                ic=ic,
                pc=pc,
                pc_name=pc_name,
                justify_left=justify_left,
                reverse=reverse,
                remove_end_ids=remove_end_ids,
                ancestor_details=detail_cols_idxs_names,
                end_details=end_detail_cols_idxs_names,
                keep_other_columns=keep_other_columns,
            )
        else:
            self.n_lvls = 1
            rns = {r[ic].lower(): rn for rn, r in enumerate(input_sheet) if r[ic]}
            for iid in self.gen_pc_base_ids(sheet=input_sheet, nodes=nodes, ic=ic, pc=pc, remove_end_ids=remove_end_ids):
                node = nodes[iid]
                if justify_left and not reverse:
                    row = deque()
                    if detail_columns:
                        row = deque(input_sheet[rns[iid]][i] for i in detail_cols_idxs_names) + row
                    row.appendleft(node.name)
                elif (justify_left and reverse) or (not justify_left and not reverse):
                    row = [node.name]
                    if detail_columns:
                        row.extend(input_sheet[rns[iid]][i] for i in detail_cols_idxs_names)
                elif not justify_left and reverse:
                    row = []
                    if detail_columns:
                        row.extend(input_sheet[rns[iid]][i] for i in reversed(detail_cols_idxs_names))
                    row.append(node.name)
                if node.ps[pc]:
                    iid = node.ps[pc]
                    node = nodes[iid]
                    lvl = 2
                    self.n_lvls = max(self.n_lvls, 2)
                    while iid:
                        if justify_left and not reverse:
                            if detail_columns:
                                row.extendleft(input_sheet[rns[iid]][i] for i in reversed(detail_cols_idxs_names))
                            row.appendleft(node.name)
                        elif (justify_left and reverse) or (not justify_left and not reverse):
                            row.append(node.name)
                            if detail_columns:
                                row.extend(input_sheet[rns[iid]][i] for i in detail_cols_idxs_names)
                        elif not justify_left and reverse:
                            if detail_columns:
                                row.extend(input_sheet[rns[iid]][i] for i in reversed(detail_cols_idxs_names))
                            row.append(node.name)

                        if node.ps[pc]:
                            lvl += 1
                            self.n_lvls = max(self.n_lvls, lvl)
                            iid = node.ps[pc]
                            node = nodes[iid]
                        else:
                            break

                output_sheet.append(row if isinstance(row, list) else list(row))

            equalize_sublist_lens(output_sheet)

            if justify_left and not reverse:
                output_sheet = list(map(shift_elements_to_start, output_sheet))
                for i in range(self.n_lvls):
                    output_headers.append(f"{pc_name}_{i}")
                    if detail_columns:
                        output_headers.extend(f"{detail_name}_{i}" for detail_name in detail_cols_idxs_names.values())

            elif justify_left and reverse:
                for i in reversed(range(self.n_lvls)):
                    output_headers.append(f"{pc_name}_{i}")
                    if detail_columns:
                        output_headers.extend(f"{detail_name}_{i}" for detail_name in detail_cols_idxs_names.values())

            elif not justify_left and not reverse:
                output_sheet = [r[::-1] for r in output_sheet]
                for i in reversed(range(self.n_lvls)):
                    output_headers.append(f"{pc_name}_{i}")
                    if detail_columns:
                        output_headers.extend(f"{detail_name}_{i}" for detail_name in detail_cols_idxs_names.values())
                output_headers = output_headers[::-1]

            elif not justify_left and reverse:
                output_sheet = list(map(shift_elements_to_end, output_sheet))
                for i in range(self.n_lvls):
                    output_headers.append(f"{pc_name}_{i}")
                    if detail_columns:
                        output_headers.extend(f"{detail_name}_{i}" for detail_name in detail_cols_idxs_names.values())
                output_headers = output_headers[::-1]

        if empty_cells_to_none:
            for rn in range(len(output_sheet)):
                for cn in range(len(output_sheet[rn])):
                    if not output_sheet[rn][cn]:
                        output_sheet[rn][cn] = None

        if add_index:
            return [["Index"] + output_headers] + [[f"{rn}"] + r for rn, r in enumerate(output_sheet)]
        return [output_headers] + output_sheet

    def _add_single_hierarchy_column_ids(
        self,
        data: list[list[str]],
        hier_cols: list[int],
        to_add: dict,
        ids_parents_tally: dict,
    ) -> None:
        # A single hierarchy column has no parent column to pair with, so the
        # pair walk never records the ID.
        if len(hier_cols) != 1:
            return
        col = hier_cols[0]
        for r in islice(data, 1, None):
            ID = r[col]
            if not ID:
                continue
            ik = ID.lower()
            if ik not in to_add:
                to_add[ik] = (ID, "")
            if ik not in ids_parents_tally:
                ids_parents_tally[ik] = defaultdict(int)
            ids_parents_tally[ik][""] += 1

    def _process_detail_columns(
        self, fmt: int, hier_cols_detail_cols: dict, ids_details_tally: dict, idx: int, r: list[str]
    ) -> None:
        ik = r[idx].lower()
        if ik not in ids_details_tally:
            ids_details_tally[ik] = {}
        if fmt in (1, 3):
            for det_col_enum, det_col in enumerate(hier_cols_detail_cols[idx]):
                if det_col_enum not in ids_details_tally[ik]:
                    ids_details_tally[ik][det_col_enum] = defaultdict(int)
                ids_details_tally[ik][det_col_enum][r[det_col]] += 1
        elif fmt in (2, 4):
            for hcol, det_cols in hier_cols_detail_cols.items():
                for det_col in det_cols:
                    if det_col not in ids_details_tally[ik]:
                        ids_details_tally[ik][det_col] = defaultdict(int)
                    if hcol == idx:
                        ids_details_tally[ik][det_col][r[det_col]] += 1

    def convert_flattened_to_normal(
        self,
        data: list[list[str]] | None = None,
        hier_cols: list[int] | None = None,
        rowlen: None | int = None,
        fmt: int = 1,
        warnings: list[object] | None = None,
    ) -> tuple[list[list[str]], int, int, list[int]]:
        """
        1. Top -> Base
        2. Top -> Base With Unique Detail Columns
        3. Base -> Top
        4. Base -> Top With Unique Detail Columns
        """
        if data is None:
            data = []
        if hier_cols is None:
            hier_cols = []
        if warnings is None:
            warnings = []
        # xlsx/csv loaders drop trailing empty cells, so shallower tree rows
        # are shorter than the hierarchy column indexes unless we pad first
        rowlen = equalize_sublist_lens(data, len_=rowlen)
        to_add, ids_parents_tally = {}, {}
        detail_cols = sorted(set(range(rowlen)).difference(hier_cols))
        # justify left means the detail columns are on the right hand side of
        # each hierarchy column
        justify_left = (
            not hier_cols[0]
            or (hier_cols[0] and hier_cols[-1] < rowlen - 1)
            or (not hier_cols[0] and hier_cols[-1] == rowlen - 1)
        )
        hier_cols_detail_cols = {}

        if detail_cols and justify_left:
            hier_cols_detail_cols = {
                hier_col: (
                    list(range(hier_col + 1, hier_cols[i + 1]))
                    if i < len(hier_cols) - 1
                    else list(range(hier_col + 1, rowlen))
                )
                for i, hier_col in enumerate(hier_cols)
            }
        elif detail_cols and not justify_left:
            hier_cols_detail_cols = {
                hier_col: list(range(hier_cols[i - 1] + 1, hier_col)) if i else list(range(hier_col))
                for i, hier_col in enumerate(hier_cols)
            }

        if detail_cols:
            ids_details_tally = {}
            not_detail_cols_or_hier_cols = sorted(
                set(range(rowlen))
                - ({idx for detail_cols in hier_cols_detail_cols.values() for idx in detail_cols} | set(hier_cols))
            )
            # if justify left any extra columns are at the start
            if not_detail_cols_or_hier_cols:
                attach_to = min(hier_cols_detail_cols) if justify_left else max(hier_cols_detail_cols)
                if justify_left:
                    hier_cols_detail_cols[attach_to] += not_detail_cols_or_hier_cols
                else:
                    hier_cols_detail_cols[attach_to] = not_detail_cols_or_hier_cols + hier_cols_detail_cols[attach_to]
                not_detail_cols_or_hier_cols = []

            if fmt in (1, 3):
                # use hier column with most detail columns next to it to determine new detail column names
                hcol_w_most_dcols = max(
                    hier_cols_detail_cols.items(), key=lambda kv: len(kv[1]), default=(hier_cols[0], [])
                )[0]
                detail_col_names = [data[0][detail_col] for detail_col in hier_cols_detail_cols[hcol_w_most_dcols]]

            elif fmt in (2, 4):
                # all detail columns are unique
                detail_col_names = [
                    data[0][detail_col]
                    for detail_col_list in hier_cols_detail_cols.values()
                    for detail_col in detail_col_list
                ]
            num_detail_cols = sum(map(len, hier_cols_detail_cols.values()))
            num_detail_cols_to_be_added = len(detail_col_names)

            # Top - Base
            if fmt in (1, 2):
                for rn, r in enumerate(islice(data, 1, None), 1):
                    # details
                    for idx in reversed(hier_cols):
                        if r[idx]:
                            self._process_detail_columns(fmt, hier_cols_detail_cols, ids_details_tally, idx, r)

                    # ids
                    for idx, (idcol, pcol) in enumerate(zip(reversed(hier_cols), islice(reversed(hier_cols), 1, None))):
                        ID = r[idcol]
                        ik = ID.lower()
                        par = r[pcol]
                        pk = par.lower()
                        if ik:
                            if not par:
                                try:
                                    par = next(r[i] for i in islice(reversed(hier_cols), idx + 1, None) if r[i])
                                    pk = par.lower()
                                    warnings.append(f" - Missing ID in hierarchy column {data[0][pcol]} row #{rn + 1}")
                                except Exception:
                                    pass
                            if ik not in ids_parents_tally:
                                ids_parents_tally[ik] = defaultdict(int)
                            ids_parents_tally[ik][pk] += 1
                            if ik not in to_add:
                                to_add[ik] = (ID, par)
                        if pcol == hier_cols[0] and pk not in to_add and par:
                            to_add[pk] = (par, "")

            # Base - Top
            elif fmt in (3, 4):
                for rn, r in enumerate(islice(data, 1, None), 1):
                    # details
                    for idx in hier_cols:
                        if r[idx]:
                            self._process_detail_columns(fmt, hier_cols_detail_cols, ids_details_tally, idx, r)

                    # ids
                    for idx, (idcol, pcol) in enumerate(zip(hier_cols, islice(hier_cols, 1, None))):
                        ID = r[idcol]
                        ik = ID.lower()
                        par = r[pcol]
                        pk = par.lower()
                        if ik:
                            if not par:
                                try:
                                    par = next(r[i] for i in islice(hier_cols, idx + 1, None) if r[i])
                                    pk = par.lower()
                                    warnings.append(f" - Missing ID in hierarchy column {data[0][pcol]} row #{rn + 1}")
                                except Exception:
                                    pass
                            if ik not in ids_parents_tally:
                                ids_parents_tally[ik] = defaultdict(int)
                            ids_parents_tally[ik][pk] += 1
                            if ik not in to_add:
                                to_add[ik] = (ID, par)
                        if pcol == hier_cols[-1] and pk not in to_add and par:
                            to_add[pk] = (par, "")
            self._add_single_hierarchy_column_ids(data, hier_cols, to_add, ids_parents_tally)
            # details
            for ik, dct in ids_details_tally.items():
                for det_col, detail_dct in dct.items():
                    if len(detail_dct) > 1:
                        tallies = "\n\t".join(f"{det}: {tally}" for det, tally in detail_dct.items())
                        warnings.append(
                            f" - {to_add[ik][0]} has multiple details in column '{data[0][det_col]}', "
                            f"using detail with highest tally '{max(detail_dct.items(), key=itemgetter(1))[0]}':\n\t"
                            f"{tallies}"
                        )
            # ids
            for ik, dct in ids_parents_tally.items():
                if len(dct) > 1:
                    tallies = "\n\t".join(f"{to_add[pk][0]}: {num}" for pk, num in dct.items() if pk)
                    chosen_pk = max(dct.items(), key=itemgetter(1))[0]
                    chosen_par = to_add[chosen_pk][0] if chosen_pk else ""
                    to_add[ik] = (to_add[ik][0], chosen_par)
                    warnings.append(
                        f" - {to_add[ik][0]} has multiple parents, "
                        f"using parent with highest tally '{chosen_par}':\n\t"
                        f"{tallies}"
                    )
            output = [["ID", "PARENT"] + detail_col_names]
            for ID, par in to_add.values():
                ik = ID.lower()
                if ids_details_tally[ik]:
                    details = [
                        max(detail_dct.items(), key=itemgetter(1))[0] if detail_dct else ""
                        for detail_dct in ids_details_tally[ik].values()
                    ]
                    if len(details) < num_detail_cols_to_be_added:
                        details += list(repeat("", num_detail_cols_to_be_added - len(details)))
                    output.append([ID, par] + details)
                else:
                    output.append([ID, par] + list(repeat("", num_detail_cols)))
            return output, max(map(len, output), default=0), 0, [1]

        elif not detail_cols:
            # Top - Base
            if fmt in (1, 2):
                for rn, r in enumerate(islice(data, 1, None), 1):
                    for idx, (idcol, pcol) in enumerate(zip(reversed(hier_cols), islice(reversed(hier_cols), 1, None))):
                        ID = r[idcol]
                        ik = ID.lower()
                        par = r[pcol]
                        pk = par.lower()
                        if ik:
                            if not par:
                                try:
                                    par = next(r[i] for i in islice(reversed(hier_cols), idx + 1, None) if r[i])
                                    pk = par.lower()
                                    warnings.append(f" - Missing ID in hierarchy column {data[0][pcol]} row #{rn + 1}")
                                except Exception:
                                    pass
                            if ik not in ids_parents_tally:
                                ids_parents_tally[ik] = defaultdict(int)
                            ids_parents_tally[ik][pk] += 1
                            if ik not in to_add:
                                to_add[ik] = (ID, par)
                        if pcol == hier_cols[0] and pk not in to_add and par:
                            to_add[pk] = (par, "")

            # Base - Top
            elif fmt in (3, 4):
                for rn, r in enumerate(islice(data, 1, None), 1):
                    for idx, (idcol, pcol) in enumerate(zip(hier_cols, islice(hier_cols, 1, None))):
                        ID = r[idcol]
                        ik = ID.lower()
                        par = r[pcol]
                        pk = par.lower()
                        if ik:
                            if not par:
                                try:
                                    par = next(r[i] for i in islice(hier_cols, idx + 1, None) if r[i])
                                    pk = par.lower()
                                    warnings.append(f" - Missing ID in hierarchy column {data[0][pcol]} row #{rn + 1}")
                                except Exception:
                                    pass
                            if ik not in ids_parents_tally:
                                ids_parents_tally[ik] = defaultdict(int)
                            ids_parents_tally[ik][pk] += 1
                            if ik not in to_add:
                                to_add[ik] = (ID, par)
                        if pcol == hier_cols[-1] and pk not in to_add and par:
                            to_add[pk] = (par, "")
            self._add_single_hierarchy_column_ids(data, hier_cols, to_add, ids_parents_tally)

            for ik, dct in ids_parents_tally.items():
                if len(dct) > 1:
                    lp = "\n\t".join(f"{to_add[pk][0]}: {num}" for pk, num in dct.items() if pk)
                    chosen_pk = max(dct.items(), key=itemgetter(1))[0]
                    chosen_par = to_add[chosen_pk][0] if chosen_pk else ""
                    to_add[ik] = (to_add[ik][0], chosen_par)
                    warnings.append(
                        f" - {to_add[ik][0]} has multiple different parents, "
                        f"using parent with highest tally ({chosen_par}):\n\t"
                        f"{lp}"
                    )
            output = [["ID", "PARENT"]] + [[ID, par] for ID, par in to_add.values()]
            return output, max(map(len, output), default=0), 0, [1]

    def convert_indented_tree_detail_adjacent_to_normal(
        self,
        data: list[list[str]] | None = None,
    ) -> tuple[list[list[str]], int, int, list[int]]:
        output, parents = [], []
        for row in data:
            for level, value in enumerate(row):
                if value:
                    parents = parents[
                        : next(
                            (
                                len(parents) - i
                                for i, (parent_level, _) in enumerate(reversed(parents))
                                if parent_level < level
                            ),
                            0,
                        )
                    ]
                    parent = parents[-1][1] if parents else ""
                    with contextlib.suppress(Exception):
                        detail = next((e for e in row[level + 1 :] if e), "")
                    if detail:
                        output.append([value, parent, detail])
                    else:
                        output.append([value, parent])
                    parents.append((level, value))
                    break
        if not output:
            return [], 0, 0, [1]
        rowlen = equalize_sublist_lens(output)
        output = [["ID", "PARENT_1"]] + output if rowlen <= 2 else [["ID", "PARENT_1", "DETAIL_1"]] + output
        return output, rowlen, 0, [1]

    def convert_indented_tree_details_adjacent_to_normal(
        self,
        data: list[list[str]] | None = None,
    ) -> tuple[list[list[str]], int, int, list[int]]:
        output, parents = [], []
        for row in data:
            for level, value in enumerate(row):
                if value:
                    parents = parents[
                        : next(
                            (
                                len(parents) - i
                                for i, (parent_level, _) in enumerate(reversed(parents))
                                if parent_level < level
                            ),
                            0,
                        )
                    ]
                    parent = parents[-1][1] if parents else ""
                    details = row[level + 1 :]
                    try:
                        details = details[: len(details) - next(i for i, e in enumerate(reversed(details)) if e)]
                    except Exception:
                        details = []
                    if details:
                        output.append([value, parent] + details)
                    else:
                        output.append([value, parent])
                    parents.append((level, value))
                    break
        if not output:
            return [], 0, 0, [1]
        rowlen = equalize_sublist_lens(output)
        output = [["ID", "PARENT_1"] + [f"DETAIL_{n}" for n in range(1, len(output[0]) - 1)]] + output
        return output, rowlen, 0, [1]

    def convert_indented_tree_with_header_to_normal(
        self,
        data: list[list[str]] | None = None,
    ) -> tuple[list[list[str]], int, int, list[int]]:
        # Assumes data has header
        output, parents = [], []
        details_start = 0
        for row in islice(data, 1, None):
            for col, value in enumerate(row):
                if value:
                    details_start = max(details_start, col)
                    break
        details_start += 1
        for row in islice(data, 1, None):
            for level, value in enumerate(row):
                if value:
                    parents = parents[
                        : next(
                            (
                                len(parents) - i
                                for i, (parent_level, _) in enumerate(reversed(parents))
                                if parent_level < level
                            ),
                            0,
                        )
                    ]
                    parent = parents[-1][1] if parents else ""
                    details = row[details_start:]
                    try:
                        details = details[: len(details) - next(i for i, e in enumerate(reversed(details)) if e)]
                    except Exception:
                        details = []
                    if details:
                        output.append([value, parent] + details)
                    else:
                        output.append([value, parent])
                    parents.append((level, value))
                    break
        if not output:
            return [], 0, 0, [1]
        header = [["ID", "PARENT_1"] + data[0][details_start:]]
        output = header + output
        rowlen = equalize_sublist_lens(output)
        return output, rowlen, 0, [1]

    def build_level_indent(
        self,
        sheet: list[list[str]],
        nodes: dict[str, Node],
        ic: int,
        h: int,
        detail_cols: list[int],
        detail_names: list[str],
        fmt: int,
        name_col: int,
        auto_sort: bool,
        top_iids: list[str],
    ) -> list[list[str]]:
        # 5: one detail in the cell after the ID. 6: every detail after the ID.
        # 7: header row, IDs in fixed level columns, details in fixed columns on the right.
        cols = list(detail_cols)
        names = list(detail_names)
        if len(names) < len(cols):
            names.extend("" for _ in range(len(cols) - len(names)))
        else:
            names = names[: len(cols)]
        if fmt == 5:
            cols = cols[:1]
            names = names[:1]
        rns = {row[ic].lower(): i for i, row in enumerate(sheet) if ic < len(row) and row[ic]}
        records: list[tuple[int, str, list[str]]] = []
        max_level = 0
        for iid, level in _level_indent_preorder(nodes, h, auto_sort, top_iids):
            if iid not in rns:
                continue
            src = sheet[rns[iid]]
            records.append((level, _sheet_cell(src, name_col), [_sheet_cell(src, c) for c in cols]))
            max_level = max(max_level, level)
        if fmt == 7:
            max_level = max(max_level, 1)
            rows = [[f"Level{i}" for i in range(max_level)] + names]
            for level, name, details in records:
                row = [""] * max_level
                if 1 <= level <= max_level:
                    row[level - 1] = name
                row.extend(details)
                rows.append(row)
            return rows
        rows = []
        for level, name, details in records:
            row = [""] * (level - 1)
            row.append(name)
            row.extend(details)
            rows.append(row)
        if rows:
            equalize_sublist_lens(rows)
        return rows


def _sheet_cell(row: list[str], col: int) -> str:
    if col >= len(row) or row[col] is None:
        return ""
    value = row[col]
    return value if isinstance(value, str) else f"{value}"


def _level_indent_preorder(
    nodes: dict[str, Node],
    h: int,
    auto_sort: bool,
    top_iids: list[str],
) -> Generator[tuple[str, int]]:
    if auto_sort:
        with_children = []
        without_children = []
        for iid, node in nodes.items():
            if node.ps[h] == "":
                if node.cn[h]:
                    with_children.append(iid)
                else:
                    without_children.append(iid)
        tops = sorted(with_children, key=sort_key) + sorted(without_children, key=sort_key)
    else:
        tops = [iid for iid in top_iids if iid in nodes]
    stack: list[tuple[str, int]] = []
    top_iter = iter(tops)
    while True:
        if not stack:
            try:
                iid = next(top_iter)
            except StopIteration:
                break
            yield iid, 1
            stack.extend((child, 2) for child in reversed(nodes[iid].cn[h]) if child in nodes)
        else:
            iid, level = stack.pop()
            if iid not in nodes:
                continue
            yield iid, level
            stack.extend((child, level + 1) for child in reversed(nodes[iid].cn[h]) if child in nodes)


class SearchResult:
    __slots__ = ("column", "exact", "hierarchy", "iid", "term", "text", "type_")

    def __init__(
        self,
        hierarchy: int,
        text: str,
        iid: str,
        column: int,
        term: str,
        type_: int,  # 0 for id, 1 for detail, 2 for either
        exact: bool,
    ):
        self.hierarchy = hierarchy
        self.text = text
        self.iid = iid
        self.column = column
        self.term = term
        self.type_ = type_
        self.exact = exact


class Node:
    __slots__ = ("cn", "name", "ps")

    def __init__(
        self,
        name: str,
        hrs: list[int],
        cn: dict[int, list[str]] | None = None,
        ps: dict[int, None | str] | None = None,
    ) -> None:
        self.name: str = name
        self.cn = cn if cn else {v: [] for v in hrs}
        self.ps = ps if ps else dict.fromkeys(hrs)


def _canonical_header_type(type_: str) -> str:
    if type_ == "Numerical Detail":
        return "Number"
    if type_.endswith(" Detail"):
        return type_[:-7]
    return type_


def normalize_header_type(type_: str) -> str:
    """Map stored column types onto ID, Parent, or Text.

    Older files used Number, Date, and names like 'Numerical Detail'. Those
    become Text so existing workbooks open with their cell values unchanged.
    """
    type_ = _canonical_header_type(type_)
    if type_ in ("Number", "Date"):
        return "Text"
    if type_ in ("ID", "Parent", "Text"):
        return type_
    return "Text"


class Header:
    __slots__ = (
        "formatting",
        "name",
        "type_",
        "validation",
    )

    def __init__(
        self,
        name: str,
        type_: Literal[
            "ID",
            "Parent",
            "Text",
            "Number",
            "Date",
        ] = "Text",
        formatting: None | list[object] = None,
        validation: None | list[str] = None,
    ):
        self.name = name
        self.type_ = normalize_header_type(type_)
        if formatting is None or _canonical_header_type(type_) in ("Number", "Date"):
            # Number/Date rules were comparisons such as "> 100"; they cannot
            # match as text, so they are dropped when the column becomes Text.
            self.formatting = []
        else:
            self.formatting = [tuple(x) for x in formatting]
        if validation is None:
            self.validation = []
        else:
            self.validation = validation


# t = type, deleted (1) or changed (0)
class RowStorage:
    __slots__ = ("row", "t")

    def __init__(self, t, r):
        self.t = t
        self.row = r


def _reject_non_detail_columns(
    columns: None | list[int],
    headers: list[str],
    id_col: int,
    parent_cols: list[int],
    label: str,
) -> None:
    if columns is None:
        return
    parents = set(parent_cols)
    problems = []
    seen = set()
    for i in columns:
        if i in seen:
            continue
        seen.add(i)
        if i < 0 or i >= len(headers):
            problems.append(f"column {i} is outside the header row")
        elif i == id_col:
            problems.append(f"column {i} ({headers[i]}) is the ID column")
        elif i in parents:
            problems.append(f"column {i} ({headers[i]}) is a parent column")
    if problems:
        raise Exception(f"{label}: " + "; ".join(problems))


def tk_trees_api(
    api_action: Literal["flatten", "unflatten"],
    input_filepath: str,
    output_filepath: str,
    all_parent_column_indexes: list[int],
    input_sheet: str | int = 0,
    output_sheet: str | None = None,
    csv_delimiter: str | Literal["tab"] = ",",
    order: Literal["top-base", "base-top"] = "top-base",
    unique: bool = False,
    justify_left: bool = False,
    detail_columns: bool = False,
    add_index: bool = False,
    overwrite_file: bool = False,
    flatten_id_column: int | None = None,
    flatten_parent_column: int | None = None,
    detail_cols_indices: None | list[int] = None,
    end_detail_cols_indices: None | list[int] = None,
    keep_other_columns: bool | None = None,
) -> None:
    try:
        dialect = csv_dialect_from_delim(csv_delimiter)

        overwrite_file = "w" if overwrite_file else "x"
        kind = output_kind(output_filepath)

        sheet = []
        row_len = 0

        # ___________ LOAD FILE AND DATA ___________________

        if not input_filepath.lower().endswith((".xlsx", ".xlsm", ".csv", ".tsv", ".json")):
            raise Exception("Input file must be .xlsx / .xlsm / .csv / .tsv / .json")

        json_format = (1, "records")
        if input_filepath.lower().endswith((".csv", ".tsv")):
            with open(input_filepath, "r") as fh:
                temp_data = fh.read()
            sheet = csv_str_x_data(temp_data)

        elif input_filepath.lower().endswith((".xlsx", ".xlsm")):
            with open(input_filepath, "rb") as fh:
                in_mem = io.BytesIO(fh.read())
            wb = load_workbook(in_mem, read_only=True, data_only=True)
            if isinstance(input_sheet, int):
                input_sheet = wb.sheetnames[input_sheet]
            ws = wb[input_sheet]
            ws.reset_dimensions()
            sheet = ws_x_data(ws)
            wb.close()

        elif input_filepath.lower().endswith(".json"):
            j = get_json_from_file(input_filepath)
            if not (json_format := get_json_format(j)):
                raise Exception("Invalid json file")
            sheet = json_to_sheet(
                j,
                format_=json_format[0],
                key=json_format[1],
                get_format=False,
            )

        row_len = max(map(len, sheet), default=0)

        if api_action == "flatten":
            if unique:
                raise Exception("unique is only valid with the unflatten action")
            if flatten_id_column is None or flatten_parent_column is None:
                raise Exception("flatten requires id and parent column indexes")
            if detail_cols_indices is not None and not detail_columns:
                raise Exception("--detail-columns requires --details")
            if end_detail_cols_indices is not None and not detail_columns:
                raise Exception("--end-detail-columns requires --details")
            if keep_other_columns is not None and not end_detail_cols_indices:
                raise Exception("--keep-other-columns requires --end-detail-columns")
            headers_orig = sheet.pop(0)
            _reject_non_detail_columns(
                detail_cols_indices,
                headers_orig,
                flatten_id_column,
                all_parent_column_indexes,
                "Detail column list",
            )
            _reject_non_detail_columns(
                end_detail_cols_indices,
                headers_orig,
                flatten_id_column,
                all_parent_column_indexes,
                "End detail column list",
            )
            sheet, nodes, _warnings, _ = TreeBuilder().build(
                input_sheet=sheet,
                output_sheet=[],
                row_len=row_len,
                ic=flatten_id_column,
                hiers=all_parent_column_indexes,
                nodes={},
                warnings=[],
                add_warnings=True,
                skip_1st=False,
                fix_associate=True,
            )
            data = TreeBuilder().build_flattened(
                input_sheet=sheet,
                output_sheet=[],
                nodes=nodes,
                headers=headers_orig,
                ic=flatten_id_column,
                pc=flatten_parent_column,
                hiers=all_parent_column_indexes,
                detail_columns=detail_columns,
                justify_left=justify_left,
                reverse=order == "base-top",
                add_index=add_index,
                detail_cols_indices=detail_cols_indices,
                end_detail_cols_indices=end_detail_cols_indices,
                keep_other_columns=True if keep_other_columns is None else keep_other_columns,
            )

        elif api_action == "unflatten":
            if order == "top-base":
                fmt = 2 if unique else 1
            elif order == "base-top":
                fmt = 4 if unique else 3
            else:
                raise Exception(f"order must be top-base or base-top, not '{order}'")
            data = TreeBuilder().convert_flattened_to_normal(
                data=sheet,
                hier_cols=all_parent_column_indexes,
                rowlen=row_len,
                fmt=fmt,
            )[0]
        else:
            raise Exception(f"API action must be flatten or unflatten, not '{api_action}'")
        if kind == "csv":
            to_csv(
                filepath=output_filepath,
                overwrite=overwrite_file,
                dialect=dialect,
                data=data,
            )
        elif kind == "xlsx":
            if output_sheet is None:
                output_sheet = input_sheet if isinstance(input_sheet, str) else "Sheet1"
            to_xlsx(
                filepath=output_filepath,
                sheetname=output_sheet,
                data=data,
                overwrite=overwrite_file,
            )
        else:
            to_json(
                filepath=output_filepath,
                data=data,
                format_=json_format[0],
                overwrite=overwrite_file,
            )

    except Exception as error:
        try_write_error_log(f"{error}")
        raise SystemExit(1) from None
