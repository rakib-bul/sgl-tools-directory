#ifndef UNICODE
#define UNICODE
#endif
#ifndef _UNICODE
#define _UNICODE
#endif
#define WIN32_LEAN_AND_MEAN
#define NOMINMAX

#include <windows.h>
#include <commctrl.h>
#include <commdlg.h>

#include "engines.hpp"

#include <algorithm>
#include <memory>
#include <optional>
#include <string>
#include <vector>

namespace {

constexpr int IDI_SGL_TOOLS_SUITE = 101;

constexpr COLORREF COL_BG = RGB(192, 192, 192);
constexpr COLORREF COL_NAVY = RGB(0, 0, 128);
constexpr COLORREF COL_WHITE = RGB(255, 255, 255);
constexpr COLORREF COL_BLACK = RGB(0, 0, 0);
constexpr COLORREF COL_LINE = RGB(221, 235, 247);
constexpr COLORREF COL_FLOOR = RGB(252, 228, 214);
constexpr COLORREF COL_GRAND = RGB(248, 203, 173);
constexpr COLORREF COL_TOTAL = RGB(212, 208, 200);

enum ControlId {
    ID_MENU_OPEN = 1001,
    ID_MENU_EXPORT = 1002,
    ID_MENU_EXIT = 1003,
    ID_MENU_TOOL_BASE = 1010, // +0..3
    ID_MENU_ABOUT = 1020,

    ID_TOOL_BTN_BASE = 2000, // +0..3
    ID_EDIT_INPUT = 2010,
    ID_BTN_BROWSE_IN = 2011,
    ID_EDIT_OUTPUT = 2012,
    ID_BTN_BROWSE_OUT = 2013,
    ID_BTN_LOAD = 2014,
    ID_BTN_EXPORT = 2015,
    ID_COMBO_VIEW = 2016,

    ID_RADIO_DHU_SEWING = 2100,
    ID_RADIO_DHU_FINISHING = 2101,
    ID_COMBO_STORE_SHEET = 2110,
    ID_PO_COL_BASE = 2200, // +0..19

    ID_LISTVIEW = 2300,
    ID_STATUSBAR = 2301,
};

std::wstring to_wide(const std::string& utf8) {
    if (utf8.empty()) return L"";
    int len = MultiByteToWideChar(CP_UTF8, 0, utf8.c_str(), static_cast<int>(utf8.size()), nullptr, 0);
    std::wstring out(static_cast<size_t>(len), L'\0');
    MultiByteToWideChar(CP_UTF8, 0, utf8.c_str(), static_cast<int>(utf8.size()), &out[0], len);
    return out;
}

std::wstring get_window_text_w(HWND hwnd) {
    int len = GetWindowTextLengthW(hwnd);
    std::wstring buf(static_cast<size_t>(len) + 1, L'\0');
    GetWindowTextW(hwnd, &buf[0], len + 1);
    buf.resize(static_cast<size_t>(len));
    return buf;
}

struct AppState {
    HWND hwnd = nullptr;
    HFONT font_ui = nullptr;
    HFONT font_bold = nullptr;
    HBRUSH brush_bg = nullptr;
    HBRUSH brush_navy = nullptr;

    sgl::ToolKind active_tool = sgl::ToolKind::PoWise;
    sgl::DhuMode dhu_mode = sgl::DhuMode::Sewing;

    // Controls
    HWND tool_btns[4]{};
    HWND banner_label = nullptr;
    HWND lbl_in = nullptr, edit_in = nullptr, btn_in = nullptr;
    HWND lbl_out = nullptr, edit_out = nullptr, btn_out = nullptr;
    HWND btn_load = nullptr, btn_export = nullptr;
    HWND lbl_view = nullptr, combo_view = nullptr;

    // Tool-specific options
    HWND opt_group = nullptr;
    std::vector<HWND> po_checks;
    HWND dhu_radio_sew = nullptr, dhu_radio_fin = nullptr;
    HWND store_lbl_sheet = nullptr, store_combo_sheet = nullptr;
    HWND ship_kpi_labels[8]{};
    HWND ship_kpi_vals[8]{};

    HWND listview = nullptr;
    HWND statusbar = nullptr;

    // Loaded data
    std::optional<sgl::PoReport> po_rep;
    std::optional<sgl::DhuReport> dhu_rep;
    std::optional<sgl::StoreReport> store_rep;
    std::optional<sgl::ShipmentReport> ship_rep;
    sgl::PreviewData preview;
    std::wstring loaded_path;
    bool auto_output = true;
};

AppState g_app;

const wchar_t* tool_title(sgl::ToolKind t) {
    switch (t) {
        case sgl::ToolKind::PoWise: return L"PO Wise Production Report (Sewing 95)";
        case sgl::ToolKind::Dhu: return L"DHU Report Maker 95 (Sewing & Finishing)";
        case sgl::ToolKind::Store: return L"Store Return & Replace Report";
        case sgl::ToolKind::Shipment: return L"Shipment Report 2026 (Ex-Factory)";
    }
    return L"SGL Tools Suite";
}

void set_status(const std::wstring& s1, const std::wstring& s2) {
    SendMessageW(g_app.statusbar, SB_SETTEXTW, 0, reinterpret_cast<LPARAM>(s1.c_str()));
    SendMessageW(g_app.statusbar, SB_SETTEXTW, 1, reinterpret_cast<LPARAM>(s2.c_str()));
    SendMessageW(g_app.statusbar, SB_SETTEXTW, 2, reinterpret_cast<LPARAM>(L"Southern Garments Ltd"));
}

std::vector<std::string> selected_po_columns() {
    std::vector<std::string> out;
    const auto& all = sgl::PoReport::all_columns();
    for (size_t i = 0; i < g_app.po_checks.size() && i < all.size(); ++i) {
        if (SendMessageW(g_app.po_checks[i], BM_GETCHECK, 0, 0) == BST_CHECKED) {
            out.push_back(all[i]);
        }
    }
    return out;
}

void populate_listview(size_t table_idx) {
    SendMessageW(g_app.listview, WM_SETREDRAW, FALSE, 0);
    ListView_DeleteAllItems(g_app.listview);
    while (ListView_DeleteColumn(g_app.listview, 0)) {}

    if (table_idx < g_app.preview.tables.size()) {
        const auto& tbl = g_app.preview.tables[table_idx];
        for (size_t c = 0; c < tbl.headers.size(); ++c) {
            LVCOLUMNW col{};
            col.mask = LVCF_TEXT | LVCF_WIDTH | LVCF_FMT;
            std::wstring h = to_wide(tbl.headers[c]);
            col.pszText = const_cast<wchar_t*>(h.c_str());
            col.cx = (c == 0) ? 175 : 105;
            col.fmt = (c == 0) ? LVCFMT_LEFT : LVCFMT_RIGHT;
            ListView_InsertColumn(g_app.listview, static_cast<int>(c), &col);
        }
        for (size_t r = 0; r < tbl.rows.size(); ++r) {
            const auto& row = tbl.rows[r];
            LVITEMW item{};
            item.mask = LVIF_TEXT | LVIF_PARAM;
            item.iItem = static_cast<int>(r);
            item.lParam = static_cast<LPARAM>(r);
            std::wstring first = row.cells.empty() ? L"" : to_wide(row.cells[0]);
            item.pszText = const_cast<wchar_t*>(first.c_str());
            ListView_InsertItem(g_app.listview, &item);
            for (size_t c = 1; c < row.cells.size(); ++c) {
                std::wstring val = to_wide(row.cells[c]);
                ListView_SetItemText(g_app.listview, static_cast<int>(r), static_cast<int>(c),
                                     const_cast<wchar_t*>(val.c_str()));
            }
        }
    }
    SendMessageW(g_app.listview, WM_SETREDRAW, TRUE, 0);
    InvalidateRect(g_app.listview, nullptr, TRUE);
}

void refresh_preview_ui(bool keep_view = false) {
    int prev_sel = keep_view ? static_cast<int>(SendMessageW(g_app.combo_view, CB_GETCURSEL, 0, 0)) : 0;
    SendMessageW(g_app.combo_view, CB_RESETCONTENT, 0, 0);
    for (const auto& t : g_app.preview.tables) {
        std::wstring w = to_wide(t.name);
        SendMessageW(g_app.combo_view, CB_ADDSTRING, 0, reinterpret_cast<LPARAM>(w.c_str()));
    }
    int sel = (prev_sel >= 0 && prev_sel < static_cast<int>(g_app.preview.tables.size())) ? prev_sel : 0;
    if (!g_app.preview.tables.empty()) {
        SendMessageW(g_app.combo_view, CB_SETCURSEL, sel, 0);
        populate_listview(static_cast<size_t>(sel));
    } else {
        populate_listview(0);
    }

    // Update KPI cards for Shipment
    for (size_t i = 0; i < 8; ++i) {
        std::wstring val = (i < g_app.preview.kpis.size()) ? to_wide(g_app.preview.kpis[i].second) : L"-";
        SetWindowTextW(g_app.ship_kpi_vals[i], val.c_str());
    }

    // Update Store sheet combo if available
    if (g_app.active_tool == sgl::ToolKind::Store && !g_app.preview.sheet_names.empty()) {
        SendMessageW(g_app.store_combo_sheet, CB_RESETCONTENT, 0, 0);
        int active_idx = 0;
        for (size_t i = 0; i < g_app.preview.sheet_names.size(); ++i) {
            std::wstring sn = to_wide(g_app.preview.sheet_names[i]);
            SendMessageW(g_app.store_combo_sheet, CB_ADDSTRING, 0, reinterpret_cast<LPARAM>(sn.c_str()));
            if (g_app.store_rep && g_app.store_rep->sheet_name == g_app.preview.sheet_names[i]) {
                active_idx = static_cast<int>(i);
            }
        }
        SendMessageW(g_app.store_combo_sheet, CB_SETCURSEL, active_idx, 0);
    }

    set_status(to_wide(g_app.preview.status_text), to_wide(g_app.preview.meta_text));
}

void update_default_output(const std::wstring& input_path) {
    if (!g_app.auto_output && !get_window_text_w(g_app.edit_out).empty()) return;
    size_t slash = input_path.find_last_of(L"\\/");
    std::wstring dir = (slash == std::wstring::npos) ? L"" : input_path.substr(0, slash + 1);
    std::wstring name = to_wide(g_app.preview.default_output_name);
    if (name.empty()) name = L"report_output.xlsx";
    SetWindowTextW(g_app.edit_out, (dir + name).c_str());
    g_app.auto_output = true;
}

bool load_current_tool(const std::string& store_sheet = "") {
    std::wstring path = get_window_text_w(g_app.edit_in);
    if (path.empty()) {
        MessageBoxW(g_app.hwnd, L"Please select an input XLSX file.", L"Missing Input", MB_OK | MB_ICONWARNING);
        return false;
    }
    try {
        switch (g_app.active_tool) {
            case sgl::ToolKind::PoWise:
                g_app.po_rep = sgl::PoReport::load(path);
                g_app.preview = g_app.po_rep->build_preview(selected_po_columns());
                break;
            case sgl::ToolKind::Dhu:
                g_app.dhu_rep = sgl::DhuReport::load(path, g_app.dhu_mode);
                g_app.preview = g_app.dhu_rep->build_preview();
                break;
            case sgl::ToolKind::Store:
                g_app.store_rep = sgl::StoreReport::load(path, store_sheet);
                g_app.preview = g_app.store_rep->build_preview();
                break;
            case sgl::ToolKind::Shipment:
                g_app.ship_rep = sgl::ShipmentReport::load(path);
                g_app.preview = g_app.ship_rep->build_preview();
                break;
        }
        g_app.loaded_path = path;
        refresh_preview_ui(false);
        update_default_output(path);
        return true;
    } catch (const std::exception& ex) {
        set_status(L"Error loading workbook", L"Check file format");
        MessageBoxW(g_app.hwnd, to_wide(ex.what()).c_str(), L"Cannot Load Workbook", MB_OK | MB_ICONERROR);
        return false;
    }
}

void browse_input() {
    wchar_t buf[MAX_PATH] = {};
    OPENFILENAMEW ofn{};
    ofn.lStructSize = sizeof(ofn);
    ofn.hwndOwner = g_app.hwnd;
    ofn.lpstrFilter = L"Excel Workbooks (*.xlsx)\0*.xlsx\0All Files (*.*)\0*.*\0";
    ofn.lpstrFile = buf;
    ofn.nMaxFile = MAX_PATH;
    ofn.Flags = OFN_FILEMUSTEXIST | OFN_PATHMUSTEXIST;
    ofn.lpstrTitle = L"Open Input Excel File";
    if (GetOpenFileNameW(&ofn)) {
        SetWindowTextW(g_app.edit_in, buf);
        g_app.auto_output = true;
        load_current_tool();
    }
}

void browse_output() {
    std::wstring cur = get_window_text_w(g_app.edit_out);
    wchar_t buf[MAX_PATH] = {};
    if (!cur.empty() && cur.size() < MAX_PATH) wcscpy(buf, cur.c_str());

    OPENFILENAMEW ofn{};
    ofn.lStructSize = sizeof(ofn);
    ofn.hwndOwner = g_app.hwnd;
    ofn.lpstrFilter = L"Excel Workbooks (*.xlsx)\0*.xlsx\0All Files (*.*)\0*.*\0";
    ofn.lpstrFile = buf;
    ofn.nMaxFile = MAX_PATH;
    ofn.lpstrDefExt = L"xlsx";
    ofn.Flags = OFN_OVERWRITEPROMPT | OFN_PATHMUSTEXIST;
    ofn.lpstrTitle = L"Save Excel Report As";
    if (GetSaveFileNameW(&ofn)) {
        SetWindowTextW(g_app.edit_out, buf);
        g_app.auto_output = false;
    }
}

void export_current_tool() {
    std::wstring in_path = get_window_text_w(g_app.edit_in);
    if (in_path.empty() || in_path != g_app.loaded_path) {
        if (!load_current_tool()) return;
    }
    std::wstring out_path = get_window_text_w(g_app.edit_out);
    if (out_path.empty()) {
        browse_output();
        out_path = get_window_text_w(g_app.edit_out);
        if (out_path.empty()) return;
    }
    try {
        switch (g_app.active_tool) {
            case sgl::ToolKind::PoWise:
                g_app.po_rep->export_xlsx(out_path, selected_po_columns());
                break;
            case sgl::ToolKind::Dhu:
                g_app.dhu_rep->export_xlsx(out_path);
                break;
            case sgl::ToolKind::Store:
                g_app.store_rep->export_xlsx(out_path);
                break;
            case sgl::ToolKind::Shipment:
                g_app.ship_rep->export_xlsx(out_path);
                break;
        }
        set_status(L"Exported: " + out_path, to_wide(g_app.preview.meta_text));
        MessageBoxW(g_app.hwnd, (L"Excel report saved successfully:\n\n" + out_path).c_str(),
                    L"Export Complete", MB_OK | MB_ICONINFORMATION);
    } catch (const std::exception& ex) {
        set_status(L"Export failed", L"");
        MessageBoxW(g_app.hwnd, to_wide(ex.what()).c_str(), L"Export Failed", MB_OK | MB_ICONERROR);
    }
}

void layout_controls(int w, int h) {
    if (!g_app.listview) return;
    const int pad = 8;
    int y = pad;

    // 1. Tool switcher bar
    int btn_w = (w - pad * 5) / 4;
    for (int i = 0; i < 4; ++i) {
        MoveWindow(g_app.tool_btns[i], pad + i * (btn_w + pad), y, btn_w, 26, TRUE);
    }
    y += 32;

    // 2. Navy banner
    MoveWindow(g_app.banner_label, pad, y, w - 2 * pad, 24, TRUE);
    y += 30;

    // 3. Input / Output / Action bar
    int bw = 84;
    int ew = w - 2 * pad - 85 - bw - 12;
    MoveWindow(g_app.lbl_in, pad, y + 3, 82, 20, TRUE);
    MoveWindow(g_app.edit_in, pad + 85, y, ew, 22, TRUE);
    MoveWindow(g_app.btn_in, w - pad - bw, y - 1, bw, 24, TRUE);
    y += 28;

    MoveWindow(g_app.lbl_out, pad, y + 3, 82, 20, TRUE);
    MoveWindow(g_app.edit_out, pad + 85, y, ew, 22, TRUE);
    MoveWindow(g_app.btn_out, w - pad - bw, y - 1, bw, 24, TRUE);
    y += 28;

    MoveWindow(g_app.btn_load, pad, y, 120, 25, TRUE);
    MoveWindow(g_app.btn_export, pad + 128, y, 130, 25, TRUE);
    MoveWindow(g_app.lbl_view, w - pad - 245, y + 4, 40, 20, TRUE);
    MoveWindow(g_app.combo_view, w - pad - 200, y, 200, 220, TRUE);
    y += 32;

    // 4. Tool-specific options panel
    int opt_h = 44;
    if (g_app.active_tool == sgl::ToolKind::PoWise) opt_h = 74;
    else if (g_app.active_tool == sgl::ToolKind::Shipment) opt_h = 54;

    MoveWindow(g_app.opt_group, pad, y, w - 2 * pad, opt_h, TRUE);

    if (g_app.active_tool == sgl::ToolKind::PoWise) {
        int cols = 7;
        int cw = (w - 2 * pad - 16) / cols;
        for (size_t i = 0; i < g_app.po_checks.size(); ++i) {
            int r = static_cast<int>(i) / cols;
            int c = static_cast<int>(i) % cols;
            MoveWindow(g_app.po_checks[i], pad + 10 + c * cw, y + 18 + r * 18, cw - 4, 17, TRUE);
        }
    } else if (g_app.active_tool == sgl::ToolKind::Dhu) {
        MoveWindow(g_app.dhu_radio_sew, pad + 12, y + 17, 140, 20, TRUE);
        MoveWindow(g_app.dhu_radio_fin, pad + 165, y + 17, 140, 20, TRUE);
    } else if (g_app.active_tool == sgl::ToolKind::Store) {
        MoveWindow(g_app.store_lbl_sheet, pad + 12, y + 19, 85, 20, TRUE);
        MoveWindow(g_app.store_combo_sheet, pad + 100, y + 16, 260, 200, TRUE);
    } else if (g_app.active_tool == sgl::ToolKind::Shipment) {
        int kw = (w - 2 * pad - 20) / 8;
        for (int i = 0; i < 8; ++i) {
            MoveWindow(g_app.ship_kpi_labels[i], pad + 10 + i * kw, y + 14, kw - 4, 16, TRUE);
            MoveWindow(g_app.ship_kpi_vals[i], pad + 10 + i * kw, y + 31, kw - 4, 18, TRUE);
        }
    }
    y += opt_h + 6;

    // 5. Status bar
    SendMessageW(g_app.statusbar, WM_SIZE, 0, 0);
    RECT sb_rc{};
    GetWindowRect(g_app.statusbar, &sb_rc);
    int sb_h = sb_rc.bottom - sb_rc.top;
    int parts[3] = {w - 390, w - 160, -1};
    SendMessageW(g_app.statusbar, SB_SETPARTS, 3, reinterpret_cast<LPARAM>(parts));

    // 6. ListView
    int lv_h = std::max(100, h - y - sb_h - pad);
    MoveWindow(g_app.listview, pad, y, w - 2 * pad, lv_h, TRUE);
}

void switch_tool(sgl::ToolKind tool) {
    g_app.active_tool = tool;
    SetWindowTextW(g_app.banner_label, (std::wstring(L" ") + tool_title(tool)).c_str());

    for (int i = 0; i < 4; ++i) {
        LONG_PTR st = GetWindowLongPtrW(g_app.tool_btns[i], GWL_STYLE);
        if (i == static_cast<int>(tool)) st |= BS_DEFPUSHBUTTON;
        else st &= ~BS_DEFPUSHBUTTON;
        SetWindowLongPtrW(g_app.tool_btns[i], GWL_STYLE, st);
        InvalidateRect(g_app.tool_btns[i], nullptr, TRUE);
    }

    const wchar_t* opt_title = L" Options ";
    if (tool == sgl::ToolKind::PoWise) opt_title = L" Columns ";
    else if (tool == sgl::ToolKind::Dhu) opt_title = L" Report Mode ";
    else if (tool == sgl::ToolKind::Store) opt_title = L" Workbook Sheet ";
    else if (tool == sgl::ToolKind::Shipment) opt_title = L" Shipment Summary KPIs ";
    SetWindowTextW(g_app.opt_group, opt_title);

    for (HWND h : g_app.po_checks) ShowWindow(h, tool == sgl::ToolKind::PoWise ? SW_SHOW : SW_HIDE);
    ShowWindow(g_app.dhu_radio_sew, tool == sgl::ToolKind::Dhu ? SW_SHOW : SW_HIDE);
    ShowWindow(g_app.dhu_radio_fin, tool == sgl::ToolKind::Dhu ? SW_SHOW : SW_HIDE);
    ShowWindow(g_app.store_lbl_sheet, tool == sgl::ToolKind::Store ? SW_SHOW : SW_HIDE);
    ShowWindow(g_app.store_combo_sheet, tool == sgl::ToolKind::Store ? SW_SHOW : SW_HIDE);
    for (int i = 0; i < 8; ++i) {
        ShowWindow(g_app.ship_kpi_labels[i], tool == sgl::ToolKind::Shipment ? SW_SHOW : SW_HIDE);
        ShowWindow(g_app.ship_kpi_vals[i], tool == sgl::ToolKind::Shipment ? SW_SHOW : SW_HIDE);
    }

    g_app.loaded_path.clear();
    g_app.preview = sgl::PreviewData{};
    refresh_preview_ui(false);
    set_status(L"Ready", L"No file loaded");

    RECT rc{};
    GetClientRect(g_app.hwnd, &rc);
    layout_controls(rc.right, rc.bottom);
}

void create_ui(HWND hwnd) {
    g_app.hwnd = hwnd;
    g_app.font_ui = CreateFontW(-12, 0, 0, 0, FW_NORMAL, FALSE, FALSE, FALSE,
                                DEFAULT_CHARSET, OUT_DEFAULT_PRECIS, CLIP_DEFAULT_PRECIS,
                                DEFAULT_QUALITY, DEFAULT_PITCH | FF_SWISS, L"MS Sans Serif");
    g_app.font_bold = CreateFontW(-12, 0, 0, 0, FW_BOLD, FALSE, FALSE, FALSE,
                                  DEFAULT_CHARSET, OUT_DEFAULT_PRECIS, CLIP_DEFAULT_PRECIS,
                                  DEFAULT_QUALITY, DEFAULT_PITCH | FF_SWISS, L"MS Sans Serif");
    g_app.brush_bg = CreateSolidBrush(COL_BG);
    g_app.brush_navy = CreateSolidBrush(COL_NAVY);

    // Menu
    HMENU menubar = CreateMenu();
    HMENU file_m = CreatePopupMenu();
    AppendMenuW(file_m, MF_STRING, ID_MENU_OPEN, L"&Open Input XLSX...\tCtrl+O");
    AppendMenuW(file_m, MF_STRING, ID_MENU_EXPORT, L"&Export to Excel...\tCtrl+S");
    AppendMenuW(file_m, MF_SEPARATOR, 0, nullptr);
    AppendMenuW(file_m, MF_STRING, ID_MENU_EXIT, L"E&xit");
    AppendMenuW(menubar, MF_POPUP, reinterpret_cast<UINT_PTR>(file_m), L"&File");

    HMENU tool_m = CreatePopupMenu();
    AppendMenuW(tool_m, MF_STRING, ID_MENU_TOOL_BASE + 0, L"1. PO Wise Production");
    AppendMenuW(tool_m, MF_STRING, ID_MENU_TOOL_BASE + 1, L"2. DHU Report Maker");
    AppendMenuW(tool_m, MF_STRING, ID_MENU_TOOL_BASE + 2, L"3. Store Report");
    AppendMenuW(tool_m, MF_STRING, ID_MENU_TOOL_BASE + 3, L"4. Shipment Report");
    AppendMenuW(menubar, MF_POPUP, reinterpret_cast<UINT_PTR>(tool_m), L"&Tools");

    HMENU help_m = CreatePopupMenu();
    AppendMenuW(help_m, MF_STRING, ID_MENU_ABOUT, L"&About...");
    AppendMenuW(menubar, MF_POPUP, reinterpret_cast<UINT_PTR>(help_m), L"&Help");
    SetMenu(hwnd, menubar);

    auto make_ctrl = [&](const wchar_t* cls, const wchar_t* txt, DWORD style, DWORD ex, int id, bool bold = false) {
        HWND h = CreateWindowExW(ex, cls, txt, WS_CHILD | WS_VISIBLE | style,
                                 0, 0, 100, 20, hwnd, reinterpret_cast<HMENU>(static_cast<INT_PTR>(id)),
                                 GetModuleHandleW(nullptr), nullptr);
        SendMessageW(h, WM_SETFONT, reinterpret_cast<WPARAM>(bold ? g_app.font_bold : g_app.font_ui), TRUE);
        return h;
    };

    const wchar_t* btn_names[4] = {L"1. PO Wise Report", L"2. DHU Report", L"3. Store Report", L"4. Shipment Report"};
    for (int i = 0; i < 4; ++i) {
        g_app.tool_btns[i] = make_ctrl(L"BUTTON", btn_names[i], BS_PUSHBUTTON, 0, ID_TOOL_BTN_BASE + i, true);
    }

    g_app.banner_label = make_ctrl(L"STATIC", L" PO Wise Production Report", SS_LEFT | SS_CENTERIMAGE, 0, 0, true);

    g_app.lbl_in = make_ctrl(L"STATIC", L"Input XLSX:", SS_LEFT, 0, 0);
    g_app.edit_in = make_ctrl(L"EDIT", L"", ES_AUTOHSCROLL, WS_EX_CLIENTEDGE, ID_EDIT_INPUT);
    g_app.btn_in = make_ctrl(L"BUTTON", L"Browse...", BS_PUSHBUTTON, 0, ID_BTN_BROWSE_IN);

    g_app.lbl_out = make_ctrl(L"STATIC", L"Output XLSX:", SS_LEFT, 0, 0);
    g_app.edit_out = make_ctrl(L"EDIT", L"", ES_AUTOHSCROLL, WS_EX_CLIENTEDGE, ID_EDIT_OUTPUT);
    g_app.btn_out = make_ctrl(L"BUTTON", L"Browse...", BS_PUSHBUTTON, 0, ID_BTN_BROWSE_OUT);

    g_app.btn_load = make_ctrl(L"BUTTON", L"Load && Preview", BS_PUSHBUTTON, 0, ID_BTN_LOAD, true);
    g_app.btn_export = make_ctrl(L"BUTTON", L"Export to Excel", BS_PUSHBUTTON, 0, ID_BTN_EXPORT, true);
    g_app.lbl_view = make_ctrl(L"STATIC", L"View:", SS_RIGHT, 0, 0);
    g_app.combo_view = make_ctrl(L"COMBOBOX", L"", CBS_DROPDOWNLIST | WS_VSCROLL, 0, ID_COMBO_VIEW);

    g_app.opt_group = make_ctrl(L"BUTTON", L" Columns ", BS_GROUPBOX, 0, 0);

    const auto& po_cols = sgl::PoReport::all_columns();
    for (size_t i = 0; i < po_cols.size(); ++i) {
        HWND cb = make_ctrl(L"BUTTON", to_wide(po_cols[i]).c_str(), BS_AUTOCHECKBOX, 0,
                            ID_PO_COL_BASE + static_cast<int>(i));
        SendMessageW(cb, BM_SETCHECK, BST_CHECKED, 0);
        g_app.po_checks.push_back(cb);
    }

    g_app.dhu_radio_sew = make_ctrl(L"BUTTON", L"Sewing Output", BS_AUTORADIOBUTTON | WS_GROUP, 0, ID_RADIO_DHU_SEWING);
    g_app.dhu_radio_fin = make_ctrl(L"BUTTON", L"Finishing", BS_AUTORADIOBUTTON, 0, ID_RADIO_DHU_FINISHING);
    SendMessageW(g_app.dhu_radio_sew, BM_SETCHECK, BST_CHECKED, 0);

    g_app.store_lbl_sheet = make_ctrl(L"STATIC", L"Select Sheet:", SS_LEFT, 0, 0);
    g_app.store_combo_sheet = make_ctrl(L"COMBOBOX", L"", CBS_DROPDOWNLIST | WS_VSCROLL, 0, ID_COMBO_STORE_SHEET);

    const wchar_t* kpi_titles[8] = {
        L"Ex-Factory Qty", L"Ex-Factory Value", L"Cartons", L"Sales Minutes",
        L"Sales CM", L"Avg. Unit Price", L"Orders / Styles", L"On-time Lines"
    };
    for (int i = 0; i < 8; ++i) {
        g_app.ship_kpi_labels[i] = make_ctrl(L"STATIC", kpi_titles[i], SS_LEFT, 0, 0);
        g_app.ship_kpi_vals[i] = make_ctrl(L"STATIC", L"-", SS_LEFT, WS_EX_STATICEDGE, 0, true);
    }

    g_app.listview = CreateWindowExW(WS_EX_CLIENTEDGE, WC_LISTVIEWW, L"",
                                     WS_CHILD | WS_VISIBLE | LVS_REPORT | LVS_SINGLESEL | LVS_SHOWSELALWAYS,
                                     0, 0, 100, 100, hwnd, reinterpret_cast<HMENU>(ID_LISTVIEW),
                                     GetModuleHandleW(nullptr), nullptr);
    SendMessageW(g_app.listview, WM_SETFONT, reinterpret_cast<WPARAM>(g_app.font_ui), TRUE);
    ListView_SetExtendedListViewStyle(g_app.listview, LVS_EX_FULLROWSELECT | LVS_EX_GRIDLINES | LVS_EX_DOUBLEBUFFER);

    g_app.statusbar = CreateWindowExW(0, STATUSCLASSNAMEW, L"",
                                      WS_CHILD | WS_VISIBLE | SBARS_SIZEGRIP,
                                      0, 0, 0, 0, hwnd, reinterpret_cast<HMENU>(ID_STATUSBAR),
                                      GetModuleHandleW(nullptr), nullptr);
    SendMessageW(g_app.statusbar, WM_SETFONT, reinterpret_cast<WPARAM>(g_app.font_ui), TRUE);

    switch_tool(sgl::ToolKind::PoWise);
}

LRESULT CALLBACK WndProc(HWND hwnd, UINT msg, WPARAM wParam, LPARAM lParam) {
    switch (msg) {
        case WM_CREATE:
            create_ui(hwnd);
            return 0;

        case WM_SIZE:
            layout_controls(LOWORD(lParam), HIWORD(lParam));
            return 0;

        case WM_CTLCOLORSTATIC: {
            HDC hdc = reinterpret_cast<HDC>(wParam);
            HWND ctrl = reinterpret_cast<HWND>(lParam);
            if (ctrl == g_app.banner_label) {
                SetTextColor(hdc, COL_WHITE);
                SetBkColor(hdc, COL_NAVY);
                return reinterpret_cast<LRESULT>(g_app.brush_navy);
            }
            SetTextColor(hdc, COL_BLACK);
            SetBkColor(hdc, COL_BG);
            return reinterpret_cast<LRESULT>(g_app.brush_bg);
        }

        case WM_CTLCOLORBTN:
            SetBkColor(reinterpret_cast<HDC>(wParam), COL_BG);
            return reinterpret_cast<LRESULT>(g_app.brush_bg);

        case WM_NOTIFY: {
            auto* nm = reinterpret_cast<NMHDR*>(lParam);
            if (nm->idFrom == ID_LISTVIEW && nm->code == NM_CUSTOMDRAW) {
                auto* cd = reinterpret_cast<NMLVCUSTOMDRAW*>(lParam);
                if (cd->nmcd.dwDrawStage == CDDS_PREPAINT) return CDRF_NOTIFYITEMDRAW;
                if (cd->nmcd.dwDrawStage == CDDS_ITEMPREPAINT) {
                    int view_idx = static_cast<int>(SendMessageW(g_app.combo_view, CB_GETCURSEL, 0, 0));
                    size_t row_idx = static_cast<size_t>(cd->nmcd.dwItemSpec);
                    if (view_idx >= 0 && view_idx < static_cast<int>(g_app.preview.tables.size())) {
                        const auto& rows = g_app.preview.tables[static_cast<size_t>(view_idx)].rows;
                        if (row_idx < rows.size()) {
                            const std::string& kind = rows[row_idx].kind;
                            if (kind == "line") cd->clrTextBk = COL_LINE;
                            else if (kind == "floor") cd->clrTextBk = COL_FLOOR;
                            else if (kind == "grand") cd->clrTextBk = COL_GRAND;
                            else if (kind == "total") cd->clrTextBk = COL_TOTAL;
                            if (!kind.empty()) SelectObject(cd->nmcd.hdc, g_app.font_bold);
                        }
                    }
                    return CDRF_NEWFONT;
                }
            }
            break;
        }

        case WM_COMMAND: {
            int id = LOWORD(wParam);
            int code = HIWORD(wParam);
            if (id == ID_MENU_EXIT) {
                DestroyWindow(hwnd);
                return 0;
            }
            if (id == ID_MENU_OPEN || id == ID_BTN_BROWSE_IN) {
                browse_input();
                return 0;
            }
            if (id == ID_BTN_BROWSE_OUT) {
                browse_output();
                return 0;
            }
            if (id == ID_BTN_LOAD) {
                load_current_tool();
                return 0;
            }
            if (id == ID_MENU_EXPORT || id == ID_BTN_EXPORT) {
                export_current_tool();
                return 0;
            }
            if (id == ID_MENU_ABOUT) {
                MessageBoxW(hwnd,
                            L"SGL Tools Suite (Standalone C++ Win32 Edition)\n"
                            L"Southern Garments Ltd — MIS\n\n"
                            L"Combined tools:\n"
                            L"1. PO Wise Production Report (Sewing 95)\n"
                            L"2. DHU Report Maker (Sewing & Finishing)\n"
                            L"3. Store Return & Replace Report\n"
                            L"4. Shipment Report 2026 (Excel Export)",
                            L"About SGL Tools Suite", MB_OK | MB_ICONINFORMATION);
                return 0;
            }
            if (id >= ID_TOOL_BTN_BASE && id < ID_TOOL_BTN_BASE + 4) {
                switch_tool(static_cast<sgl::ToolKind>(id - ID_TOOL_BTN_BASE));
                return 0;
            }
            if (id >= ID_MENU_TOOL_BASE && id < ID_MENU_TOOL_BASE + 4) {
                switch_tool(static_cast<sgl::ToolKind>(id - ID_MENU_TOOL_BASE));
                return 0;
            }
            if (id == ID_COMBO_VIEW && code == CBN_SELCHANGE) {
                int sel = static_cast<int>(SendMessageW(g_app.combo_view, CB_GETCURSEL, 0, 0));
                if (sel >= 0) populate_listview(static_cast<size_t>(sel));
                return 0;
            }
            if (id == ID_RADIO_DHU_SEWING || id == ID_RADIO_DHU_FINISHING) {
                g_app.dhu_mode = (id == ID_RADIO_DHU_SEWING) ? sgl::DhuMode::Sewing : sgl::DhuMode::Finishing;
                if (!get_window_text_w(g_app.edit_in).empty()) load_current_tool();
                return 0;
            }
            if (id == ID_COMBO_STORE_SHEET && code == CBN_SELCHANGE) {
                int sel = static_cast<int>(SendMessageW(g_app.store_combo_sheet, CB_GETCURSEL, 0, 0));
                if (sel >= 0 && sel < static_cast<int>(g_app.preview.sheet_names.size())) {
                    load_current_tool(g_app.preview.sheet_names[static_cast<size_t>(sel)]);
                }
                return 0;
            }
            if (id >= ID_PO_COL_BASE && id < ID_PO_COL_BASE + 25 && g_app.po_rep) {
                g_app.preview = g_app.po_rep->build_preview(selected_po_columns());
                refresh_preview_ui(true);
                return 0;
            }
            break;
        }

        case WM_DESTROY:
            if (g_app.font_ui) DeleteObject(g_app.font_ui);
            if (g_app.font_bold) DeleteObject(g_app.font_bold);
            if (g_app.brush_bg) DeleteObject(g_app.brush_bg);
            if (g_app.brush_navy) DeleteObject(g_app.brush_navy);
            PostQuitMessage(0);
            return 0;
    }
    return DefWindowProcW(hwnd, msg, wParam, lParam);
}

} // namespace

int WINAPI wWinMain(HINSTANCE hInst, HINSTANCE, PWSTR, int nCmdShow) {
    INITCOMMONCONTROLSEX icc{sizeof(icc), ICC_LISTVIEW_CLASSES | ICC_BAR_CLASSES};
    InitCommonControlsEx(&icc);

    WNDCLASSEXW wc{};
    wc.cbSize = sizeof(wc);
    wc.lpfnWndProc = WndProc;
    wc.hInstance = hInst;
    wc.hCursor = LoadCursorW(nullptr, IDC_ARROW);
    wc.hIcon = static_cast<HICON>(LoadImageW(
        hInst, MAKEINTRESOURCEW(IDI_SGL_TOOLS_SUITE), IMAGE_ICON,
        GetSystemMetrics(SM_CXICON), GetSystemMetrics(SM_CYICON), 0));
    wc.hIconSm = static_cast<HICON>(LoadImageW(
        hInst, MAKEINTRESOURCEW(IDI_SGL_TOOLS_SUITE), IMAGE_ICON,
        GetSystemMetrics(SM_CXSMICON), GetSystemMetrics(SM_CYSMICON), 0));
    wc.hbrBackground = CreateSolidBrush(COL_BG);
    wc.lpszClassName = L"SglToolsSuiteWin95";
    RegisterClassExW(&wc);

    int w = 1120, h = 720;
    int sx = (GetSystemMetrics(SM_CXSCREEN) - w) / 2;
    int sy = (GetSystemMetrics(SM_CYSCREEN) - h) / 2;
    HWND hwnd = CreateWindowExW(
        0, wc.lpszClassName, L"SGL Tools Suite — Southern Garments Ltd",
        WS_OVERLAPPEDWINDOW, std::max(0, sx), std::max(0, sy), w, h,
        nullptr, nullptr, hInst, nullptr);

    ShowWindow(hwnd, nCmdShow);
    UpdateWindow(hwnd);

    MSG msg;
    while (GetMessageW(&msg, nullptr, 0, 0) > 0) {
        TranslateMessage(&msg);
        DispatchMessageW(&msg);
    }
    return static_cast<int>(msg.wParam);
}
