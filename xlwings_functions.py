from __future__ import annotations

from dataclasses import dataclass
from typing import Any
import xlwings as xw
from tkinter import ttk


# ---- Sheet header contracts (from your template) ----
EXPECTED_HEADERS: dict[str, list[str]] = {
    "PLCS": ["PlcID", "Name", "ControllerModel", "IpAddress", "Location", "Notes"],
    "NODES": ["NodeID", "NodeType", "ParentPlcID", "Protocol", "IpAddress", "Location", "Description"],
    "RACKS": ["RackID", "RackName", "NodeID", "RackType", "ChassisModel", "PowerSupplyModel", "Notes"],
    "MODULES": ["ModuleID", "ModuleName", "RackID", "Slot", "ModelNumber", "ModuleType", "ChannelCount", "Description"],
    "CHANNELS": ["ChannelID", "ModuleID", "Channel", "IoType", "SignalType", "EngineeringUnits", "Spare", "Notes"],
    "IO": ["IoID", "IoType", "ChannelID", "InstrumentTag", "WireTag", "Description", "Units", "NC",
           "RawLo", "RawHi", "EngLo", "EngHi", "Commissioned", "Notes"],
    "TAGS": ["TagID", "TagName", "DataType", "Scope", "Program", "SourceIoID", "InitialValue", "Description"],
    "TAG_SETPOINTS": ["TagPropertyID", "TagID", "PropertyName", "DataType", "Value", "Units", "Description", "Notes"],
    "DEVICES": ["DeviceID", "DeviceType", "Name", "PlcID", "UdtType", "Description"],
    "DEVICE_IO": ["ObjectIoID", "DeviceID", "Property", "Direction", "Source Type", "SourceID", "Attr"],
    "DEVICE_INTLKS": ["IntlkID", "DeviceID", "CauseTagID", "TagAttr", "Instruction", "InsParams"],
    "DEVICE_AUTO": ["DeviceID", "On/Off", "TagID", "TagAttr", "Instruction", "InsParams"],
    "SEQUENCES": ["SeqID", "TagID"],
    "SEQ_STEP": ["SeqStepID", "SeqID", "StepNum"],
    "SEQ_RULE": ["SeqStepID", "Do/Done", "TagID", "TagAttr", "Instruction", "InsParams"],
}


@dataclass(frozen=True)
class WorkbookSheets:
    PLCS: xw.Sheet
    NODES: xw.Sheet
    RACKS: xw.Sheet
    MODULES: xw.Sheet
    CHANNELS: xw.Sheet
    IO: xw.Sheet
    TAGS: xw.Sheet
    TAG_SETPOINTS: xw.Sheet
    DEVICES: xw.Sheet
    DEVICE_IO: xw.Sheet
    DEVICE_INTLKS: xw.Sheet
    DEVICE_AUTO: xw.Sheet
    SEQUENCES: xw.Sheet
    SEQ_STEP: xw.Sheet
    SEQ_RULE: xw.Sheet


@dataclass(frozen=True)
class ProjectData:
    """All workbook data loaded into memory for fast runtime access."""
    rows: dict[str, list[dict[str, Any]]]

    # common fast indexes (add more as you need)
    plcs_by_id: dict[str, dict[str, Any]]
    nodes_by_id: dict[str, dict[str, Any]]
    racks_by_id: dict[str, dict[str, Any]]
    modules_by_id: dict[str, dict[str, Any]]
    channels_by_id: dict[str, dict[str, Any]]
    io_by_id: dict[str, dict[str, Any]]
    tags_by_id: dict[str, dict[str, Any]]
    devices_by_id: dict[str, dict[str, Any]]


def open_with_xlwings(
    file_path: str,
    *,
    visible: bool = True,
    add_book: bool = False,
    read_only: bool = True,
) -> tuple[xw.App, xw.Book, WorkbookSheets]:
    """
    Open an Excel workbook via xlwings and return sheet handles for required tabs.
    Caller closes: book.close() and app.quit()
    """
    app = xw.App(visible=visible, add_book=add_book)
    try:
        book = app.books.open(file_path, read_only=read_only)

        def s(name: str) -> xw.Sheet:
            try:
                return book.sheets[name]
            except KeyError as e:
                existing = [sh.name for sh in book.sheets]
                raise KeyError(f"Missing expected sheet '{name}'. Found sheets: {existing}") from e

        sheets = WorkbookSheets(
            PLCS=s("PLCS"),
            NODES=s("NODES"),
            RACKS=s("RACKS"),
            MODULES=s("MODULES"),
            CHANNELS=s("CHANNELS"),
            IO=s("IO"),
            TAGS=s("TAGS"),
            TAG_SETPOINTS=s("TAG_SETPOINTS"),
            DEVICES=s("DEVICES"),
            DEVICE_IO=s("DEVICE_IO"),
            DEVICE_INTLKS=s("DEVICE_INTLKS"),
            DEVICE_AUTO=s("DEVICE_AUTO"),
            SEQUENCES=s("SEQUENCES"),
            SEQ_STEP=s("SEQ_STEP"),
            SEQ_RULE=s("SEQ_RULE"),
        )
        return app, book, sheets

    except Exception:
        try:
            app.quit()
        except Exception:
            pass
        raise


def is_excel_alive(app: xw.App, book: xw.Book) -> bool:
    try:
        _ = app.visible
        _ = book.name
        return True
    except Exception:
        return False


# -----------------------------
# Cache loader
# -----------------------------

def _s(v: Any) -> str:
    return "" if v is None else str(v)


def _read_table(sh: xw.Sheet, expected_headers: list[str]) -> list[dict[str, Any]]:
    # Validate header row exactly (A1 ..)
    header = sh.range((1, 1), (1, len(expected_headers))).value
    header = [_s(h).strip() for h in header]
    if header != expected_headers:
        raise ValueError(
            f"Header mismatch on sheet '{sh.name}'.\n"
            f"Expected: {expected_headers}\n"
            f"Found:    {header}"
        )

    used = sh.used_range
    if used is None or used.value is None:
        return []

    last_row = used.last_cell.row
    if last_row < 2:
        return []

    data = sh.range((2, 1), (last_row, len(expected_headers))).value
    if data is None:
        return []
    if data and not isinstance(data[0], list):
        data = [data]  # single row -> list of rows

    rows: list[dict[str, Any]] = []
    for r in data:
        r = r[: len(expected_headers)]
        if all(v is None or _s(v).strip() == "" for v in r):
            continue

        row = dict(zip(expected_headers, r))

        # Force InsParams to be string ALWAYS
        if "InsParams" in row:
            row["InsParams"] = _s(row["InsParams"])

        rows.append(row)

    return rows


def _index_by(rows: list[dict[str, Any]], key: str) -> dict[str, dict[str, Any]]:
    out: dict[str, dict[str, Any]] = {}
    for r in rows:
        k = _s(r.get(key)).strip()
        if k:
            out[k] = r
    return out


def load_all_project_data(sheets: WorkbookSheets) -> ProjectData:
    """
    Reads all required sheets into memory and builds common indexes.
    Call this from your "Update" button.
    """
    rows: dict[str, list[dict[str, Any]]] = {}

    for sheet_name, headers in EXPECTED_HEADERS.items():
        sh: xw.Sheet = getattr(sheets, sheet_name)
        rows[sheet_name] = _read_table(sh, headers)

    return ProjectData(
        rows=rows,
        plcs_by_id=_index_by(rows["PLCS"], "PlcID"),
        nodes_by_id=_index_by(rows["NODES"], "NodeID"),
        racks_by_id=_index_by(rows["RACKS"], "RackID"),
        modules_by_id=_index_by(rows["MODULES"], "ModuleID"),
        channels_by_id=_index_by(rows["CHANNELS"], "ChannelID"),
        io_by_id=_index_by(rows["IO"], "IoID"),
        tags_by_id=_index_by(rows["TAGS"], "TagID"),
        devices_by_id=_index_by(rows["DEVICES"], "DeviceID"),
    )


def format_plcs(data: ProjectData) -> str:
    plcs = data.rows.get("PLCS", [])
    lines = [f"PLCs loaded: {len(plcs)}", "-" * 60]
    for r in plcs:
        lines.append(
            f"{_s(r.get('PlcID'))} | {_s(r.get('Name'))} | "
            f"{_s(r.get('ControllerModel'))} | {_s(r.get('IpAddress'))} | {_s(r.get('Location'))}"
        )
    return "\n".join(lines)


def populate_project_treeview(tree: ttk.Treeview, data: "ProjectData") -> None:
    """
    Clears and populates a ttk.Treeview with:
    PLC -> Node -> Rack -> Module -> Channel

    Display fields:
      PLC:      PLCS.Name
      NODES:    NODES.NodeID
      RACKS:    RACKS.RackName
      MODULES:  MODULES.ModuleName
      CHANNELS: CHANNELS.ChannelID or 'Spare Ch{n}'

    Spare channels:
      If MODULES.ChannelCount has a value, render channels 0..ChannelCount-1
      and fill missing ones as 'Spare Ch{n}'.
    """

    def s(v: Any) -> str:
        return "" if v is None else str(v).strip()

    def as_int(v: Any) -> int | None:
        if v is None or v == "":
            return None
        try:
            return int(float(v))
        except Exception:
            return None

    def group_by(rows: list[dict[str, Any]], key: str) -> dict[str, list[dict[str, Any]]]:
        out: dict[str, list[dict[str, Any]]] = {}
        for r in rows:
            k = s(r.get(key))
            if k:
                out.setdefault(k, []).append(r)
        return out

    # --- Clear tree first ---
    for item in tree.get_children():
        tree.delete(item)
    
    # --- Change treeview style ---
    style = ttk.Style()
    style.configure("Treeview", font=("Arial", 11), rowheight=25)


    # --- Pull raw rows ---
    plcs = data.rows.get("PLCS", [])
    nodes = data.rows.get("NODES", [])
    racks = data.rows.get("RACKS", [])
    modules = data.rows.get("MODULES", [])
    channels = data.rows.get("CHANNELS", [])
    io_rows = data.rows.get("IO", [])

    # --- Build relationships ---
    nodes_by_plc = group_by(nodes, "ParentPlcID")
    racks_by_node = group_by(racks, "NodeID")
    modules_by_rack = group_by(modules, "RackID")
    channels_by_module = group_by(channels, "ModuleID")
    io_by_channel: dict[str, str] = {}
    for io in io_rows:
        ch_id = s(io.get("ChannelID"))
        ins_tag = s(io.get("InstrumentTag"))
        if ch_id and ins_tag and ch_id not in io_by_channel:
            io_by_channel[ch_id] = ins_tag

    # --- Sort for stable output ---
    plcs_sorted = sorted(plcs, key=lambda r: (s(r.get("Name")).lower(), s(r.get("PlcID")).lower(), s(r.get("IpAddress")).lower()))

    def module_sort_key(r: dict[str, Any]) -> tuple:
        slot = as_int(r.get("Slot"))
        return (slot if slot is not None else 10**9, s(r.get("ModuleName")).lower())

    def channel_row_sort_key(r: dict[str, Any]) -> tuple:
        ch = as_int(r.get("Channel"))
        return (ch if ch is not None else 10**9, s(r.get("ChannelID")).lower())

    # --- Populate tree ---
    for plc in plcs_sorted:                                                                                     # print all PLCs
        plc_id = s(plc.get("PlcID"))
        plc_name = s(plc.get("Name")) or f"PLC {plc_id}"
        plc_ip = s(plc.get("IpAddress"))
        plc_item = tree.insert("", "end", text=f"Controller - {plc_name} - {plc_ip}")
        tree.item(plc_item, open=True)

        plc_nodes = sorted(nodes_by_plc.get(plc_id, []), key=lambda r: s(r.get("NodeID")).lower())
        for node in plc_nodes:                                                                                  # print all nodes in PLC
            node_id = s(node.get("NodeID")) or "<Missing NodeID>"
            node_ip = s(node.get("IpAddress"))
            if node_ip:
                node_ip = f" - {node_ip}"
            node_item = tree.insert(plc_item, "end", text=f"{node_id}{node_ip}")
            tree.item(node_item, open=True)

            node_racks = sorted(racks_by_node.get(node_id, []), key=lambda r: s(r.get("RackName")).lower())
            for rack in node_racks:                                                                             # print all racks in node
                rack_id = s(rack.get("RackID"))
                rack_name = s(rack.get("RackName")) or f"Rack {rack_id}"
                rack_item = tree.insert(node_item, "end", text=rack_name)
                tree.item(rack_item, open=True)

                rack_modules = sorted(modules_by_rack.get(rack_id, []), key=module_sort_key)
                for mod in rack_modules:                                                                        # print all modules in rack
                    mod_id = s(mod.get("ModuleID"))
                    mod_name = s(mod.get("ModuleName")) or f"Module {mod_id}"
                    mod_model = s(mod.get("ModelNumber"))
                    mod_item = tree.insert(rack_item, "end", text=f"{mod_model}: {mod_name}")

                    # --- Channels + spares ---
                    cc = as_int(mod.get("ChannelCount"))
                    existing = sorted(channels_by_module.get(mod_id, []), key=channel_row_sort_key)

                    ch_map: dict[int, str] = {}
                    max_existing: int | None = None

                    for ch_row in existing:                                                                     # print all channels in module
                        ch_num = as_int(ch_row.get("Channel"))  # get channel number in rack
                        if ch_num is None:
                            continue
                        max_existing = ch_num if max_existing is None else max(max_existing, ch_num)

                        ch_id = s(ch_row.get("ChannelID"))
                        ch_map[ch_num] = ch_id if ch_id else f"Spare Ch{ch_num}"

                    if cc is not None and cc >= 0:
                        total = cc
                    elif max_existing is not None:
                        total = max_existing + 1
                    else:
                        total = 0

                    for ch_num in range(total):
                        label = ch_map.get(ch_num, f"Spare Ch{ch_num}")

                        # If this is a real channel id (not a Spare...), append IO instrument tag if present
                        if not label.startswith("Spare Ch"):
                            io_ins = io_by_channel.get(label)
                            if io_ins:
                                label = f"{label} - {io_ins}"

                        tree.insert(mod_item, "end", text=label)

        # auto-open handled when each item is created
