#include "engines.hpp"

#include <algorithm>
#include <cctype>
#include <cmath>
#include <cstdio>
#include <ctime>
#include <iomanip>
#include <set>
#include <sstream>
#include <stdexcept>
#include <unordered_map>
#include <unordered_set>

namespace sgl {

namespace {

std::string trim(const std::string& s) {
    size_t a = 0;
    while (a < s.size() && std::isspace(static_cast<unsigned char>(s[a]))) ++a;
    size_t b = s.size();
    while (b > a && std::isspace(static_cast<unsigned char>(s[b - 1]))) --b;
    return s.substr(a, b - a);
}

std::string to_lower(std::string s) {
    for (char& c : s) c = static_cast<char>(std::tolower(static_cast<unsigned char>(c)));
    return s;
}

std::string norm_alnum(const std::string& s) {
    std::string out;
    for (char c : s) {
        if (std::isalnum(static_cast<unsigned char>(c))) {
            out.push_back(static_cast<char>(std::tolower(static_cast<unsigned char>(c))));
        }
    }
    return out;
}

std::string norm_line_name(const std::string& s) {
    std::string out;
    for (char c : s) {
        if (!std::isspace(static_cast<unsigned char>(c)) && c != '-' && c != '_') {
            out.push_back(static_cast<char>(std::tolower(static_cast<unsigned char>(c))));
        }
    }
    return out;
}

std::string strip_line_prefix(const std::string& s) {
    std::string low = to_lower(s);
    if (low.compare(0, 4, "line") == 0 && low.size() > 4 && std::isspace(static_cast<unsigned char>(low[4]))) {
        size_t i = 4;
        while (i < s.size() && std::isspace(static_cast<unsigned char>(s[i]))) ++i;
        return s.substr(i);
    }
    return s;
}

bool starts_with(const std::string& s, const std::string& prefix) {
    return s.size() >= prefix.size() && s.compare(0, prefix.size(), prefix) == 0;
}

bool ends_with(const std::string& s, const std::string& suffix) {
    return s.size() >= suffix.size() && s.compare(s.size() - suffix.size(), suffix.size(), suffix) == 0;
}

std::string fmt_num(double v, int decimals = 0) {
    bool neg = v < 0;
    double av = std::abs(v);
    std::ostringstream oss;
    oss << std::fixed << std::setprecision(decimals) << av;
    std::string raw = oss.str();
    size_t dot = raw.find('.');
    std::string int_part = (dot == std::string::npos) ? raw : raw.substr(0, dot);
    std::string frac_part = (dot == std::string::npos) ? "" : raw.substr(dot);

    std::string with_commas;
    int count = 0;
    for (int i = static_cast<int>(int_part.size()) - 1; i >= 0; --i) {
        if (count > 0 && count % 3 == 0) with_commas.push_back(',');
        with_commas.push_back(int_part[static_cast<size_t>(i)]);
        ++count;
    }
    std::reverse(with_commas.begin(), with_commas.end());
    if (neg && av > 0.0) return "-" + with_commas + frac_part;
    return with_commas + frac_part;
}

std::string fmt_smart(double v) {
    if (std::abs(v - std::round(v)) < 1e-9) return fmt_num(v, 0);
    return fmt_num(v, 2);
}

std::string cell_text(const std::vector<xlsx::CellValue>& row, size_t col) {
    if (col >= row.size()) return "";
    return row[col].as_string();
}

double cell_num(const std::vector<xlsx::CellValue>& row, size_t col) {
    if (col >= row.size()) return 0.0;
    const auto& c = row[col];
    if (c.kind == xlsx::CellValue::Kind::Number) {
        return std::isfinite(c.number) ? c.number : 0.0;
    }
    return 0.0;
}

double cell_num_loose(const std::vector<xlsx::CellValue>& row, size_t col) {
    if (col >= row.size()) return 0.0;
    const auto& c = row[col];
    if (c.kind == xlsx::CellValue::Kind::Number) return std::isfinite(c.number) ? c.number : 0.0;
    if (c.kind == xlsx::CellValue::Kind::String && !c.text.empty()) {
        // Some DHU workbooks store quantities as text with thousands separators
        // (for example, "1,234").  strtod("1,234") returns 1, which silently
        // corrupts the Checked and Good columns.
        std::string normalized;
        normalized.reserve(c.text.size());
        for (char ch : c.text) {
            if (ch != ',' && ch != ' ' && ch != '\t') normalized.push_back(ch);
        }
        char* endp = nullptr;
        double v = std::strtod(normalized.c_str(), &endp);
        if (endp != normalized.c_str() && *endp == '\0' && std::isfinite(v)) return v;
    }
    return 0.0;
}

xlsx::Style make_dhu_head_style() {
    xlsx::Style s;
    s.bold = true;
    s.font_color = "FFFFFF";
    s.fill_color = "1F4E78";
    s.border_thin = true;
    s.border_color = "000000";
    s.wrap_text = true;
    s.v_align = "center";
    return s;
}

xlsx::Style make_dhu_body_style(const std::string& num_fmt = "") {
    xlsx::Style s;
    s.border_thin = true;
    s.border_color = "000000";
    s.num_fmt = num_fmt;
    return s;
}

std::string extract_dhu_period(const xlsx::Grid& grid) {
    size_t max_r = std::min<size_t>(5, grid.size());
    for (size_t r = 0; r < max_r; ++r) {
        size_t max_c = std::min<size_t>(6, grid[r].size());
        for (size_t c = 0; c < max_c; ++c) {
            const auto& cell = grid[r][c];
            if (cell.is_date && cell.kind == xlsx::CellValue::Kind::Number) {
                return xlsx::format_excel_serial_dmy(cell.number);
            }
            std::string txt = trim(cell.as_string());
            std::string low = to_lower(txt);
            if ((low.find("from ") != std::string::npos && low.find(" to ") != std::string::npos) ||
                starts_with(low, "date")) {
                return txt;
            }
        }
    }
    if (grid.size() >= 3 && !grid[2].empty() && !grid[2][0].is_empty()) {
        return trim(grid[2][0].as_string());
    }
    return "";
}

} // namespace

// ============================================================================
// 1. PO WISE PRODUCTION REPORT
// ============================================================================

namespace {

const std::vector<std::string>& po_text_cols() {
    static const std::vector<std::string> v = {"Buyer", "Job", "Style", "PO", "Item", "Color"};
    return v;
}

const std::vector<std::string>& po_num_cols() {
    static const std::vector<std::string> v = {
        "OR/Qty.", "Lay Qty", "Cutting Qty.", "Today Input", "TTL Input",
        "Today Sewing Output", "TTL Sewing Output", "TTL Rej", "Sewing WIP",
        "Previous Poly Output", "Today Poly Output", "TTL Poly Output",
        "Poly Rej.", "Poly WIP"
    };
    return v;
}

bool is_po_num_col(const std::string& col) {
    for (const auto& c : po_num_cols()) if (c == col) return true;
    return false;
}

const char* PO_NO_LINE = "No Line (Poly)";

struct PoBuildItem {
    std::vector<std::string> vals;
    std::vector<double> num_vals; // aligned with vals; valid when header is in NUMS
    std::string kind;             // "", "line", "floor", "grand"
    std::vector<int> refs;        // 0-based indices into items
};

struct PoView {
    std::string name;
    std::vector<std::string> headers;
    std::vector<PoBuildItem> items;
};

std::vector<PoView> build_po_views(const PoReport& rep, const std::vector<std::string>& selected) {
    std::unordered_set<std::string> sel(selected.begin(), selected.end());
    std::vector<std::string> detail;
    for (const auto& c : PoReport::all_columns()) {
        if (sel.count(c)) detail.push_back(c);
    }
    std::vector<std::string> summ;
    for (const auto& c : detail) {
        if (c != "Job" && c != "PO" && c != "Item" && c != "Color") summ.push_back(c);
    }

    auto merge_rows = [](const std::vector<const PoRow*>& rlist, const std::vector<std::string>& cols,
                         std::vector<std::string>& out_vals, std::vector<double>& out_nums) {
        out_vals.clear();
        out_nums.assign(cols.size(), 0.0);
        for (size_t idx = 0; idx < cols.size(); ++idx) {
            const std::string& c = cols[idx];
            if (is_po_num_col(c)) {
                double sum = 0.0;
                for (const auto* r : rlist) {
                    auto it = r->nums.find(c);
                    if (it != r->nums.end()) sum += it->second;
                }
                out_nums[idx] = sum;
                out_vals.push_back(fmt_num(sum, 0));
            } else {
                std::vector<std::string> seen;
                std::unordered_set<std::string> seen_set;
                for (const auto* r : rlist) {
                    auto it = r->text.find(c);
                    std::string val = (it != r->text.end()) ? it->second : "";
                    if (seen_set.insert(val).second) seen.push_back(val);
                }
                std::string joined;
                for (size_t j = 0; j < seen.size(); ++j) {
                    if (j > 0) joined += ", ";
                    joined += seen[j];
                }
                out_vals.push_back(joined);
            }
        }
    };

    auto make_total = [](const std::string& label, const std::vector<PoBuildItem>& items,
                         const std::vector<std::string>& cols, const std::vector<int>& refs,
                         const std::string& kind, int lead) -> PoBuildItem {
        PoBuildItem item;
        item.kind = kind;
        item.refs = refs;
        item.vals.push_back(label);
        item.num_vals.push_back(0.0);
        for (int k = 1; k < lead; ++k) {
            item.vals.push_back("");
            item.num_vals.push_back(0.0);
        }
        for (size_t n = 0; n < cols.size(); ++n) {
            if (is_po_num_col(cols[n])) {
                double s = 0.0;
                for (int r : refs) {
                    s += items[static_cast<size_t>(r)].num_vals[static_cast<size_t>(lead) + n];
                }
                item.num_vals.push_back(s);
                item.vals.push_back(fmt_num(s, 0));
            } else {
                item.num_vals.push_back(0.0);
                item.vals.push_back("");
            }
        }
        return item;
    };

    std::map<int, std::vector<const PoRow*>> floors;
    for (const auto& r : rep.rows) floors[r.floor].push_back(&r);

    std::vector<PoBuildItem> line_view, floor_view;
    std::vector<int> grand_refs;
    std::vector<PoView> floor_pages;

    for (const auto& fkv : floors) {
        int f = fkv.first;
        const auto& frows = fkv.second;

        // Preserve insertion order for lines, with NO_LINE last
        std::vector<std::string> line_order;
        std::unordered_map<std::string, std::vector<const PoRow*>> lines_map;
        for (const auto* r : frows) {
            if (lines_map.find(r->line) == lines_map.end()) line_order.push_back(r->line);
            lines_map[r->line].push_back(r);
        }
        std::stable_sort(line_order.begin(), line_order.end(), [](const std::string& a, const std::string& b) {
            return (a == PO_NO_LINE) < (b == PO_NO_LINE);
        });

        int start = static_cast<int>(line_view.size());
        for (const auto& ln : line_order) {
            PoBuildItem item;
            std::vector<std::string> mvals;
            std::vector<double> mnums;
            merge_rows(lines_map[ln], summ, mvals, mnums);
            item.vals = {"Floor " + std::to_string(f), ln};
            item.vals.insert(item.vals.end(), mvals.begin(), mvals.end());
            item.num_vals = {0.0, 0.0};
            item.num_vals.insert(item.num_vals.end(), mnums.begin(), mnums.end());
            line_view.push_back(std::move(item));
        }
        std::vector<int> refs;
        for (int i = start; i < static_cast<int>(line_view.size()); ++i) refs.push_back(i);
        grand_refs.push_back(static_cast<int>(line_view.size()));
        line_view.push_back(make_total("Floor " + std::to_string(f) + " Total", line_view, summ, refs, "floor", 2));

        {
            PoBuildItem fitem;
            std::vector<std::string> mvals;
            std::vector<double> mnums;
            merge_rows(frows, summ, mvals, mnums);
            fitem.vals = {"Floor " + std::to_string(f)};
            fitem.vals.insert(fitem.vals.end(), mvals.begin(), mvals.end());
            fitem.num_vals = {0.0};
            fitem.num_vals.insert(fitem.num_vals.end(), mnums.begin(), mnums.end());
            floor_view.push_back(std::move(fitem));
        }

        std::vector<PoBuildItem> page;
        std::vector<int> line_totals;
        for (const auto& ln : line_order) {
            int pstart = static_cast<int>(page.size());
            for (const auto* r : lines_map[ln]) {
                PoBuildItem pitem;
                pitem.vals.push_back(ln);
                pitem.num_vals.push_back(0.0);
                for (const auto& c : detail) {
                    if (is_po_num_col(c)) {
                        auto it = r->nums.find(c);
                        double nv = (it != r->nums.end()) ? it->second : 0.0;
                        pitem.num_vals.push_back(nv);
                        pitem.vals.push_back(fmt_num(nv, 0));
                    } else {
                        auto it = r->text.find(c);
                        pitem.num_vals.push_back(0.0);
                        pitem.vals.push_back(it != r->text.end() ? it->second : "");
                    }
                }
                page.push_back(std::move(pitem));
            }
            std::vector<int> prefs;
            for (int i = pstart; i < static_cast<int>(page.size()); ++i) prefs.push_back(i);
            line_totals.push_back(static_cast<int>(page.size()));
            page.push_back(make_total(ln + " Total", page, detail, prefs, "line", 1));
        }
        page.push_back(make_total("Floor " + std::to_string(f) + " Total", page, detail, line_totals, "floor", 1));
        std::vector<std::string> pheaders = {"Line"};
        pheaders.insert(pheaders.end(), detail.begin(), detail.end());
        floor_pages.push_back({"Floor " + std::to_string(f), std::move(pheaders), std::move(page)});
    }

    // Buyer Wise
    std::vector<std::string> buyer_cols;
    for (const auto& c : summ) if (c != "Buyer") buyer_cols.push_back(c);
    std::map<std::string, std::vector<const PoRow*>> buyers;
    for (const auto& r : rep.rows) {
        auto it = r.text.find("Buyer");
        buyers[it != r.text.end() ? it->second : ""].push_back(&r);
    }
    std::vector<PoBuildItem> buyer_view;
    std::vector<int> buyer_refs;
    for (const auto& bkv : buyers) {
        PoBuildItem bitem;
        std::vector<std::string> mvals;
        std::vector<double> mnums;
        merge_rows(bkv.second, buyer_cols, mvals, mnums);
        bitem.vals = {bkv.first};
        bitem.vals.insert(bitem.vals.end(), mvals.begin(), mvals.end());
        bitem.num_vals = {0.0};
        bitem.num_vals.insert(bitem.num_vals.end(), mnums.begin(), mnums.end());
        buyer_refs.push_back(static_cast<int>(buyer_view.size()));
        buyer_view.push_back(std::move(bitem));
    }
    buyer_view.push_back(make_total("Grand Total", buyer_view, buyer_cols, buyer_refs, "grand", 1));

    line_view.push_back(make_total("Grand Total", line_view, summ, grand_refs, "grand", 2));
    std::vector<int> frefs;
    for (int i = 0; i < static_cast<int>(floor_view.size()); ++i) frefs.push_back(i);
    floor_view.push_back(make_total("Grand Total", floor_view, summ, frefs, "grand", 1));

    std::vector<PoView> views;
    {
        std::vector<std::string> h = {"Floor", "Line"};
        h.insert(h.end(), summ.begin(), summ.end());
        views.push_back({"Line Wise", std::move(h), std::move(line_view)});
    }
    {
        std::vector<std::string> h = {"Floor"};
        h.insert(h.end(), summ.begin(), summ.end());
        views.push_back({"Floor Summary", std::move(h), std::move(floor_view)});
    }
    {
        std::vector<std::string> h = {"Buyer"};
        h.insert(h.end(), buyer_cols.begin(), buyer_cols.end());
        views.push_back({"Buyer Wise", std::move(h), std::move(buyer_view)});
    }
    for (auto& fp : floor_pages) views.push_back(std::move(fp));
    return views;
}

} // namespace

const std::vector<std::string>& PoReport::all_columns() {
    static const std::vector<std::string> all = []() {
        std::vector<std::string> v = po_text_cols();
        v.insert(v.end(), po_num_cols().begin(), po_num_cols().end());
        return v;
    }();
    return all;
}

PoReport PoReport::load(const std::wstring& path) {
    auto wb = xlsx::WorkbookReader::load(path);
    const auto& sh = wb.sheet(0);
    PoReport rep;
    std::unordered_map<std::string, size_t> head;
    int floor = 0;
    std::string line;
    bool has_line = false;

    const std::unordered_set<std::string> skip_lines = {"1ax", "noline(poly)"};

    for (const auto& cells : sh.rows) {
        std::string first = trim(cell_text(cells, 0));
        if (starts_with(first, "Date:")) {
            rep.date = trim(first.substr(5));
        } else if (starts_with(first, "Location")) {
            size_t fp = first.find("Floor:");
            if (fp != std::string::npos) {
                size_t p = fp + 6;
                while (p < first.size() && std::isspace(static_cast<unsigned char>(first[p]))) ++p;
                int fnum = 0;
                bool any = false;
                while (p < first.size() && std::isdigit(static_cast<unsigned char>(first[p]))) {
                    fnum = fnum * 10 + (first[p] - '0');
                    any = true;
                    ++p;
                }
                if (any) floor = fnum;
            }
            has_line = false;
            line.clear();
        } else if (first == "Line No") {
            head.clear();
            for (size_t i = 0; i < cells.size(); ++i) {
                std::string v = trim(cells[i].as_string());
                if (!v.empty()) head[v] = i;
            }
            has_line = false;
            line.clear();
            std::vector<std::string> missing;
            for (const auto& c : all_columns()) {
                if (head.find(c) == head.end()) missing.push_back(c);
            }
            if (!missing.empty()) {
                std::string msg = "Missing columns: ";
                for (size_t i = 0; i < missing.size(); ++i) {
                    if (i > 0) msg += ", ";
                    msg += missing[i];
                }
                throw std::runtime_error(msg);
            }
        } else if (ends_with(first, "Total")) {
            has_line = false;
            line.clear();
        } else if (!head.empty() && !cell_text(cells, head["Buyer"]).empty()) {
            if (!first.empty()) {
                line = strip_line_prefix(first);
                has_line = !line.empty();
            }
            std::string resolved_line = has_line ? line : PO_NO_LINE;
            if (skip_lines.count(norm_line_name(resolved_line))) continue;

            PoRow row;
            for (const auto& c : po_text_cols()) row.text[c] = cell_text(cells, head[c]);
            for (const auto& c : po_num_cols()) row.nums[c] = cell_num(cells, head[c]);
            int digit_floor = 0;
            bool has_digit = false;
            for (char ch : resolved_line) {
                if (std::isdigit(static_cast<unsigned char>(ch))) {
                    digit_floor = digit_floor * 10 + (ch - '0');
                    has_digit = true;
                } else {
                    break;
                }
            }
            row.line = resolved_line;
            row.floor = (has_line && has_digit) ? digit_floor : floor;
            rep.rows.push_back(std::move(row));
        }
    }
    if (rep.rows.empty()) {
        throw std::runtime_error("No data rows found. Is this the daily sewing report?");
    }
    return rep;
}

PreviewData PoReport::build_preview(const std::vector<std::string>& selected_cols) const {
    PreviewData pd;
    auto views = build_po_views(*this, selected_cols);
    for (const auto& v : views) {
        PreviewTable pt;
        pt.name = v.name;
        pt.headers = v.headers;
        for (const auto& it : v.items) {
            pt.rows.push_back({it.vals, it.kind});
        }
        pd.tables.push_back(std::move(pt));
    }
    pd.status_text = "Loaded " + std::to_string(rows.size()) + " rows";
    pd.meta_text = "Date: " + (date.empty() ? "-" : date);
    pd.default_output_name = "line_floor_report_" + (date.empty() ? "export" : date) + ".xlsx";
    return pd;
}

void PoReport::export_xlsx(const std::wstring& path, const std::vector<std::string>& selected_cols) const {
    auto views = build_po_views(*this, selected_cols);
    xlsx::WorkbookWriter wb;

    std::unordered_map<std::string, std::string> fills = {
        {"head", "000080"}, {"line", "DDEBF7"}, {"floor", "FCE4D6"}, {"grand", "F8CBAD"}
    };

    for (const auto& v : views) {
        auto& ws = wb.add_sheet(v.name);
        xlsx::Style title_st;
        title_st.font_name = "Arial";
        title_st.font_size = 14;
        title_st.bold = true;
        ws.set_string(1, 1, v.name + " Report", title_st);

        xlsx::Style sub_st;
        sub_st.font_name = "Arial";
        sub_st.font_size = 10;
        ws.set_string(2, 1, "Southern Garments Limited | Date: " + date, sub_st);
        ws.set_string(3, 1, "OR/Qty, Lay and Cutting repeat across rows, so totals can overstate.", sub_st);

        xlsx::Style head_st;
        head_st.font_name = "Arial";
        head_st.font_size = 10;
        head_st.bold = true;
        head_st.font_color = "FFFFFF";
        head_st.fill_color = "000080";
        head_st.border_thin = true;
        head_st.border_color = "999999";
        head_st.wrap_text = true;
        head_st.num_fmt = "#,##0;-#,##0;0";
        for (size_t c = 0; c < v.headers.size(); ++c) {
            ws.set_string(4, static_cast<int>(c + 1), v.headers[c], head_st);
            ws.set_col_width(static_cast<int>(c + 1), 16.0);
        }

        for (size_t r = 0; r < v.items.size(); ++r) {
            const auto& item = v.items[r];
            int excel_row = static_cast<int>(r + 5);
            xlsx::Style st;
            st.font_name = "Arial";
            st.font_size = 10;
            st.bold = !item.kind.empty();
            st.border_thin = true;
            st.border_color = "999999";
            st.num_fmt = "#,##0;-#,##0;0";
            if (!item.kind.empty() && fills.count(item.kind)) st.fill_color = fills[item.kind];

            for (size_t c = 0; c < v.headers.size(); ++c) {
                int col = static_cast<int>(c + 1);
                if (!item.refs.empty() && is_po_num_col(v.headers[c]) && item.refs.size() <= 255) {
                    std::string let = xlsx::col_letter(col);
                    bool contiguous = true;
                    for (size_t k = 1; k < item.refs.size(); ++k) {
                        if (item.refs[k] != item.refs[k - 1] + 1) { contiguous = false; break; }
                    }
                    std::string expr;
                    if (contiguous) {
                        expr = "SUM(" + let + std::to_string(item.refs.front() + 5) + ":" +
                               let + std::to_string(item.refs.back() + 5) + ")";
                    } else {
                        expr = "SUM(";
                        for (size_t k = 0; k < item.refs.size(); ++k) {
                            if (k > 0) expr += ",";
                            expr += let + std::to_string(item.refs[k] + 5);
                        }
                        expr += ")";
                    }
                    ws.set_formula(excel_row, col, expr, st);
                } else if (is_po_num_col(v.headers[c])) {
                    ws.set_number(excel_row, col, item.num_vals[c], st);
                } else {
                    ws.set_string(excel_row, col, item.vals[c], st);
                }
            }
        }
        ws.freeze_panes(5, 3); // C5
        ws.set_landscape(true);
        ws.set_fit_to_page(1, 0);
        ws.set_print_title_rows("4:4");
    }
    wb.save(path);
}

// ============================================================================
// 2. DHU REPORT MAKER
// ============================================================================

DhuReport DhuReport::load(const std::wstring& path, DhuMode mode) {
    auto wb = xlsx::WorkbookReader::load(path);
    const auto& grid = wb.sheet(0).rows;
    DhuReport rep;
    rep.mode = mode;
    rep.period = extract_dhu_period(grid);

    if (mode == DhuMode::Sewing) {
        if (grid.size() < 8) throw std::runtime_error("No data rows found. Check the layout settings.");
        auto find_col = [&](std::initializer_list<const char*> names, size_t fallback,
                            const char* substr_incl = nullptr,
                            std::initializer_list<const char*> substr_excl = {},
                            bool detail_first = false) -> size_t {
            // This workbook's primary headers are on Excel row 5 (zero-based
            // index 4).  Searching the defect-detail row first can find its
            // secondary "Check Qty" at the far right instead of the real
            // Check Qty column in E.
            const auto header_rows = detail_first
                ? std::vector<size_t>{5, 6, 4}
                : std::vector<size_t>{4, 5, 6};
            for (size_t r : header_rows) {
                if (r >= grid.size()) continue;
                for (size_t c = 0; c < grid[r].size(); ++c) {
                    std::string h = norm_alnum(cell_text(grid[r], c));
                    std::string sub = (r == 5 && grid.size() > 6) ? norm_alnum(cell_text(grid[6], c)) : "";
                    if (h.empty() || sub == "pct" || cell_text(grid[6], c).find('%') != std::string::npos) continue;
                    for (const char* n : names) {
                        if (h == n) return c;
                    }
                }
            }
            if (substr_incl) {
                for (size_t r : header_rows) {
                    if (r >= grid.size()) continue;
                    for (size_t c = 0; c < grid[r].size(); ++c) {
                        std::string h = norm_alnum(cell_text(grid[r], c));
                        std::string sub = (r == 5 && grid.size() > 6) ? norm_alnum(cell_text(grid[6], c)) : "";
                        if (h.empty() || sub == "pct" || cell_text(grid[6], c).find('%') != std::string::npos) continue;
                        if (h.find(substr_incl) != std::string::npos) {
                            bool excluded = false;
                            for (const char* ex : substr_excl) {
                                if (h.find(ex) != std::string::npos) { excluded = true; break; }
                            }
                            if (!excluded) return c;
                        }
                    }
                }
            }
            return fallback;
        };

        size_t c_line = find_col({"line", "lineno"}, 1);
        size_t c_buyer = find_col({"buyer", "buyername"}, 2);
        size_t c_style = find_col({"style", "styleno", "stylerefno"}, 3);
        size_t c_checked = find_col(
            {"checked", "checkqty", "checkedqty", "totalchecked", "ttlchecked", "totalcheck",
             "ttlcheck", "totalgmtscheck", "gmtscheck", "inspectqty", "totalinspected", "qcqty"},
            4, "check", {"pct", "uncheck"});
        size_t c_good = find_col(
            {"good", "goodqty", "totalgood", "okqty", "passqty", "totalpass", "freshqty"},
            5, "good", {"pct"});
        size_t c_defects = find_col(
            {"defects", "defect", "totaldefects", "totaldefect", "ttldefects", "ttldefect",
             "defectqty", "totaldefectqty", "totalgmtsdefect", "totalgmtsdefects", "noofdefects"},
            148, "defect", {"pct", "dhu", "rate", "ratio"});
        size_t c_reject = find_col(
            // In the sewing workbook, "Total Reject" is the replacement
            // bucket; the actual rejected garments are the "Reject" child
            // under the adjacent "Total Gmts" header.
            {"reject", "rejectqty", "ttlreject", "rejectpcs", "totalgmtsreject",
             "gmtsreject", "rejqty"},
            149, "reject", {"total", "balance", "replace", "pct", "ratio", "rate"}, true);
        size_t c_alter = find_col(
            {"alter", "alterqty", "totalalter", "ttlalter", "totalgmtsalter", "gmtsalter", "totalalterqty"},
            150, "alter", {"balance", "replace", "rectif", "pending", "pct", "ratio", "rate"}, true);
        size_t c_rect = find_col(
            {"rectified", "alterrectified", "rectify", "totalrectified"},
            152, "rectif", {"pct"});

        size_t def_end = std::min<size_t>(148, c_defects);
        std::vector<std::pair<size_t, std::string>> defect_cols;
        for (size_t c = 8; c < def_end; c += 2) {
            std::string dname = trim(cell_text(grid[6], c));
            if (!dname.empty()) defect_cols.push_back({c, dname});
        }
        for (size_t r = 7; r < grid.size(); ++r) {
            const auto& row = grid[r];
            std::string line = trim(cell_text(row, c_line));
            std::string col0 = trim(cell_text(row, 0));
            std::string comb = to_lower(col0 + " " + line);
            double checked = cell_num_loose(row, c_checked);
            double good = cell_num_loose(row, c_good);
            double defects = cell_num_loose(row, c_defects);
            double reject = cell_num_loose(row, c_reject);
            double alter = cell_num_loose(row, c_alter);
            double rectified = cell_num_loose(row, c_rect);

            double row_defect_sum = 0.0;
            for (const auto& dc : defect_cols) {
                double dv = cell_num_loose(row, dc.first);
                row_defect_sum += dv;
            }
            if (defects == 0.0 && row_defect_sum > 0.0) defects = row_defect_sum;
            bool any_val = (checked != 0.0 || good != 0.0 || defects != 0.0 || reject != 0.0 || alter != 0.0);
            if (line.empty() || comb.find("total") != std::string::npos || !any_val) continue;

            DhuSewingRow sr;
            sr.line = line;
            sr.buyer = trim(cell_text(row, c_buyer));
            sr.style = trim(cell_text(row, c_style));
            sr.checked = checked;
            sr.good = good;
            sr.defects = defects;
            sr.reject = reject;
            sr.alter = alter;
            sr.rectified = rectified;
            rep.sewing_rows.push_back(std::move(sr));

            for (const auto& dc : defect_cols) {
                rep.defect_totals[dc.second] += cell_num_loose(row, dc.first);
            }
        }
        if (rep.sewing_rows.empty()) throw std::runtime_error("No data rows found. Check the layout settings.");
    } else {
        auto find_fin_col = [&](std::initializer_list<const char*> names, size_t fallback,
                                const char* substr_incl = nullptr,
                                std::initializer_list<const char*> substr_excl = {}) -> size_t {
            for (size_t r : {size_t(5), size_t(4), size_t(6)}) {
                if (r >= grid.size()) continue;
                for (size_t c = 0; c < grid[r].size(); ++c) {
                    std::string h = norm_alnum(cell_text(grid[r], c));
                    if (h.empty() || cell_text(grid[r], c).find('%') != std::string::npos) continue;
                    for (const char* n : names) {
                        if (h == n) return c;
                    }
                }
            }
            if (substr_incl) {
                for (size_t r : {size_t(5), size_t(4), size_t(6)}) {
                    if (r >= grid.size()) continue;
                    for (size_t c = 0; c < grid[r].size(); ++c) {
                        std::string h = norm_alnum(cell_text(grid[r], c));
                        if (h.empty() || cell_text(grid[r], c).find('%') != std::string::npos) continue;
                        if (h.find(substr_incl) != std::string::npos) {
                            bool excluded = false;
                            for (const char* ex : substr_excl) {
                                if (h.find(ex) != std::string::npos) { excluded = true; break; }
                            }
                            if (!excluded) return c;
                        }
                    }
                }
            }
            return fallback;
        };

        size_t c_sl = find_fin_col({"sl", "slno"}, 0);
        size_t c_buyer = find_fin_col({"buyer", "buyername"}, 2);
        size_t c_style = find_fin_col({"style", "styleno", "stylerefno"}, 3);
        size_t c_checked = find_fin_col(
            {"checked", "checkqty", "checkedqty", "totalchecked", "totalcheck", "totalgmtscheck", "gmtscheck"},
            4, "check", {"pct", "uncheck"});
        size_t c_good = find_fin_col({"good", "goodqty", "totalgood", "okqty", "passqty"}, 5, "good", {"pct"});
        size_t c_defects = find_fin_col(
            {"defects", "defect", "totaldefects", "totaldefect", "ttldefects", "ttldefect", "totalgmtsdefect"},
            8, "defect", {"pct", "dhu", "rate", "ratio"});
        size_t c_reject = find_fin_col(
            {"reject", "rejectqty", "totalreject", "totalgmtsreject", "gmtsreject", "totalrejectqty"},
            9, "reject", {"balance", "replace", "pct", "ratio", "rate"});
        size_t c_alter = find_fin_col(
            {"alter", "alterqty", "totalalter", "totalgmtsalter"},
            10, "alter", {"balance", "replace", "pct", "ratio", "rate"});
        size_t c_spot = find_fin_col({"spot", "spotqty", "totalspot"}, 11, "spot", {"pct"});
        size_t c_alt_rep = find_fin_col({"alterreplace"}, 12);
        size_t c_rej_rep = find_fin_col({"rejectreplace"}, 13);
        size_t c_rej_bal = find_fin_col({"rejectbalance"}, 14);
        size_t c_alt_bal = find_fin_col({"alterbalance"}, 15);

        for (size_t r = 6; r < grid.size(); ++r) {
            const auto& row = grid[r];
            if (row.empty()) continue;
            std::string sl = trim(cell_text(row, c_sl));
            std::string buyer = trim(cell_text(row, c_buyer));
            std::string comb = to_lower(sl + " " + buyer);
            double checked = cell_num_loose(row, c_checked);
            double good = cell_num_loose(row, c_good);
            double defects = cell_num_loose(row, c_defects);
            double reject = cell_num_loose(row, c_reject);
            double alter = cell_num_loose(row, c_alter);
            double spot = cell_num_loose(row, c_spot);
            bool any_val = (checked != 0.0 || good != 0.0 || defects != 0.0 || reject != 0.0 || alter != 0.0 || spot != 0.0);
            if (sl.empty() || comb.find("total") != std::string::npos || !any_val) continue;

            DhuFinishingRow fr;
            fr.sl = sl;
            fr.buyer = buyer;
            fr.style = trim(cell_text(row, c_style));
            fr.checked = checked;
            fr.good = good;
            fr.defects = defects;
            fr.reject = reject;
            fr.alter = alter;
            fr.spot = spot;
            fr.alter_replace = cell_num_loose(row, c_alt_rep);
            fr.reject_replace = cell_num_loose(row, c_rej_rep);
            fr.reject_balance = cell_num_loose(row, c_rej_bal);
            fr.alter_balance = cell_num_loose(row, c_alt_bal);
            rep.finishing_rows.push_back(std::move(fr));
        }
        if (rep.finishing_rows.empty()) throw std::runtime_error("No finishing data rows found. Check the layout settings.");
    }
    return rep;
}

PreviewData DhuReport::build_preview() const {
    PreviewData pd;
    auto natural_less = [](const std::string& a, const std::string& b) {
        char* ea = nullptr;
        char* eb = nullptr;
        long na = std::strtol(a.c_str(), &ea, 10);
        long nb = std::strtol(b.c_str(), &eb, 10);
        if (ea != a.c_str() && eb != b.c_str() && na != nb) return na < nb;
        return a < b;
    };

    if (mode == DhuMode::Sewing) {
        PreviewTable sum_t;
        sum_t.name = "Summary";
        sum_t.headers = {"Group", "Checked", "Good", "Alter", "Reject", "Alter pending",
                         "Defects", "DHU %", "Alter %", "Reject %", "Pass %"};

        double t_chk = 0, t_good = 0, t_alt = 0, t_rej = 0, t_rect = 0, t_def = 0;
        std::map<std::string, std::vector<const DhuSewingRow*>> by_line, by_buyer, by_style;
        std::unordered_map<std::string, double> buyer_defects, style_defects;
        for (const auto& r : sewing_rows) {
            t_chk += r.checked; t_good += r.good; t_alt += r.alter;
            t_rej += r.reject; t_rect += r.rectified; t_def += r.defects;
            by_line[r.line].push_back(&r);
            by_buyer[r.buyer].push_back(&r);
            by_style[r.style].push_back(&r);
            buyer_defects[r.buyer] += r.defects;
            style_defects[r.style] += r.defects;
        }
        auto add_sum_row = [&](const std::string& label, double chk, double good, double alt,
                               double rej, double rect, double def, const std::string& kind) {
            double dhu = chk > 0 ? (100.0 * def / chk) : 0.0;
            double alt_p = chk > 0 ? (100.0 * alt / chk) : 0.0;
            double rej_p = chk > 0 ? (100.0 * rej / chk) : 0.0;
            double pass_p = chk > 0 ? (100.0 * good / chk) : 0.0;
            sum_t.rows.push_back({
                {label, fmt_num(chk), fmt_num(good), fmt_num(alt), fmt_num(rej),
                 fmt_num(alt - rect), fmt_num(def),
                 fmt_num(dhu, 2) + "%", fmt_num(alt_p, 2) + "%",
                 fmt_num(rej_p, 2) + "%", fmt_num(pass_p, 2) + "%"},
                kind
            });
        };
        add_sum_row("All lines (Total)", t_chk, t_good, t_alt, t_rej, t_rect, t_def, "total");

        std::vector<std::string> lines_sorted;
        for (const auto& kv : by_line) lines_sorted.push_back(kv.first);
        std::sort(lines_sorted.begin(), lines_sorted.end(), natural_less);

        std::string worst_line;
        double worst_line_dhu = -1.0;
        for (const auto& ln : lines_sorted) {
            double chk = 0, good = 0, alt = 0, rej = 0, rect = 0, def = 0;
            for (const auto* r : by_line[ln]) {
                chk += r->checked; good += r->good; alt += r->alter;
                rej += r->reject; rect += r->rectified; def += r->defects;
            }
            double dhu = chk > 0 ? (100.0 * def / chk) : 0.0;
            if (dhu > worst_line_dhu) { worst_line_dhu = dhu; worst_line = ln; }
            add_sum_row("Line " + ln, chk, good, alt, rej, rect, def, "");
        }
        std::vector<std::string> buyers;
        for (const auto& kv : by_buyer) buyers.push_back(kv.first);
        std::sort(buyers.begin(), buyers.end(), [&](const std::string& a, const std::string& b) {
            return buyer_defects[a] > buyer_defects[b];
        });
        for (const auto& b : buyers) {
            double chk = 0, good = 0, alt = 0, rej = 0, rect = 0, def = 0;
            for (const auto* r : by_buyer[b]) {
                chk += r->checked; good += r->good; alt += r->alter;
                rej += r->reject; rect += r->rectified; def += r->defects;
            }
            add_sum_row(b, chk, good, alt, rej, rect, def, "");
        }
        pd.tables.push_back(std::move(sum_t));

        // By Style
        PreviewTable st_t;
        st_t.name = "By Style";
        st_t.headers = {"Style", "Checked", "Good", "Alter", "Reject", "Alter pending",
                        "Defects", "DHU %", "Alter %", "Reject %", "Pass %"};
        std::vector<std::string> styles;
        for (const auto& kv : by_style) styles.push_back(kv.first);
        std::sort(styles.begin(), styles.end(), [&](const std::string& a, const std::string& b) {
            return style_defects[a] > style_defects[b];
        });
        std::string worst_style;
        double worst_style_dhu = -1.0;
        for (const auto& st : styles) {
            double chk = 0, good = 0, alt = 0, rej = 0, rect = 0, def = 0;
            for (const auto* r : by_style[st]) {
                chk += r->checked; good += r->good; alt += r->alter;
                rej += r->reject; rect += r->rectified; def += r->defects;
            }
            double dhu = chk > 0 ? (100.0 * def / chk) : 0.0;
            if (dhu > worst_style_dhu) { worst_style_dhu = dhu; worst_style = st; }
            double alt_p = chk > 0 ? (100.0 * alt / chk) : 0.0;
            double rej_p = chk > 0 ? (100.0 * rej / chk) : 0.0;
            double pass_p = chk > 0 ? (100.0 * good / chk) : 0.0;
            st_t.rows.push_back({
                {st, fmt_num(chk), fmt_num(good), fmt_num(alt), fmt_num(rej),
                 fmt_num(alt - rect), fmt_num(def),
                 fmt_num(dhu, 2) + "%", fmt_num(alt_p, 2) + "%",
                 fmt_num(rej_p, 2) + "%", fmt_num(pass_p, 2) + "%"},
                ""
            });
        }
        pd.tables.push_back(std::move(st_t));

        // Defects Pareto
        PreviewTable def_t;
        def_t.name = "Defects";
        def_t.headers = {"Defect type", "Count", "Share", "Cumulative"};
        std::vector<std::pair<std::string, double>> ranked;
        double total_def = 0;
        for (const auto& kv : defect_totals) {
            if (kv.second > 0) { ranked.push_back(kv); total_def += kv.second; }
        }
        std::sort(ranked.begin(), ranked.end(), [](const auto& a, const auto& b) { return a.second > b.second; });
        double cum = 0;
        for (const auto& kv : ranked) {
            double sh = total_def > 0 ? (100.0 * kv.second / total_def) : 0.0;
            cum += sh;
            def_t.rows.push_back({{kv.first, fmt_num(kv.second), fmt_num(sh, 1) + "%", fmt_num(cum, 1) + "%"}, ""});
        }
        pd.tables.push_back(std::move(def_t));

        // Data Quality & Analytical Insights
        PreviewTable dq_t;
        dq_t.name = "Data Quality";
        dq_t.headers = {"Check / Insight", "Result"};
        int zero_cnt = 0, silent_cnt = 0, diff_cnt = 0, rect_cnt = 0;
        double zero_chk = 0, silent_pcs = 0;
        for (const auto& r : sewing_rows) {
            if (r.defects == 0) { ++zero_cnt; zero_chk += r.checked; }
            if (r.defects == 0 && (r.alter + r.reject) > 0) { ++silent_cnt; silent_pcs += r.alter + r.reject; }
            if (r.checked != r.good + r.alter + r.reject) ++diff_cnt;
            if (r.rectified > r.alter) ++rect_cnt;
        }
        double zero_share = t_chk > 0 ? (100.0 * zero_chk / t_chk) : 0.0;
        dq_t.rows.push_back({{"Rows with no defects recorded", fmt_num(zero_cnt)}, ""});
        dq_t.rows.push_back({{"Share of checked pieces on those rows", fmt_num(zero_share, 1) + "%"}, ""});
        dq_t.rows.push_back({{"Rows with alter/reject but no defects", fmt_num(silent_cnt)}, ""});
        dq_t.rows.push_back({{"Pieces altered/rejected on those rows", fmt_num(silent_pcs)}, ""});
        dq_t.rows.push_back({{"Rows where checked differs from good + alter + reject", fmt_num(diff_cnt)}, ""});
        dq_t.rows.push_back({{"Rows where rectified exceeds altered", fmt_num(rect_cnt)}, ""});
        if (!worst_line.empty()) {
            dq_t.rows.push_back({{"Highest DHU Line", "Line " + worst_line + " (" + fmt_num(worst_line_dhu, 2) + "%)"}, ""});
        }
        if (!worst_style.empty()) {
            dq_t.rows.push_back({{"Highest DHU Style", worst_style + " (" + fmt_num(worst_style_dhu, 2) + "%)"}, ""});
        }
        if (!ranked.empty()) {
            double top_sh = total_def > 0 ? (100.0 * ranked[0].second / total_def) : 0.0;
            dq_t.rows.push_back({{"Top Defect", ranked[0].first + " (" + fmt_num(ranked[0].second) + ", " + fmt_num(top_sh, 1) + "%)"}, ""});
        }
        pd.tables.push_back(std::move(dq_t));

        pd.status_text = "Loaded " + std::to_string(sewing_rows.size()) + " sewing rows";
        pd.default_output_name = "sewing_dhu_report.xlsx";
    } else {
        PreviewTable sum_t;
        sum_t.name = "Summary";
        sum_t.headers = {"Buyer", "Checked", "Good", "Reject", "Alter", "Spot",
                         "Reject Balance", "Alter Balance", "Defects", "DHU %", "Reject %", "Alter %", "Pass %"};
        double t_chk = 0, t_good = 0, t_rej = 0, t_alt = 0, t_spot = 0, t_rb = 0, t_ab = 0, t_def = 0;
        std::map<std::string, std::vector<const DhuFinishingRow*>> by_buyer, by_style;
        std::unordered_map<std::string, double> buyer_score, style_score;
        for (const auto& r : finishing_rows) {
            t_chk += r.checked; t_good += r.good; t_rej += r.reject; t_alt += r.alter;
            t_spot += r.spot; t_rb += r.reject_balance; t_ab += r.alter_balance; t_def += r.defects;
            by_buyer[r.buyer].push_back(&r);
            by_style[r.style].push_back(&r);
            buyer_score[r.buyer] += r.defects + r.reject;
            style_score[r.style] += r.defects + r.reject;
        }
        auto add_fin_row = [&](PreviewTable& target, const std::string& label, double chk, double good, double rej, double alt,
                               double spot, double rb, double ab, double def, const std::string& kind) {
            double dhu = chk > 0 ? (100.0 * def / chk) : 0.0;
            double rj = chk > 0 ? (100.0 * rej / chk) : 0.0;
            double al = chk > 0 ? (100.0 * alt / chk) : 0.0;
            double ps = chk > 0 ? (100.0 * good / chk) : 0.0;
            target.rows.push_back({
                {label, fmt_num(chk), fmt_num(good), fmt_num(rej), fmt_num(alt), fmt_num(spot),
                 fmt_num(rb), fmt_num(ab), fmt_num(def),
                 fmt_num(dhu, 2) + "%", fmt_num(rj, 2) + "%", fmt_num(al, 2) + "%", fmt_num(ps, 2) + "%"},
                kind
            });
        };
        add_fin_row(sum_t, "All buyers (Total)", t_chk, t_good, t_rej, t_alt, t_spot, t_rb, t_ab, t_def, "total");
        std::vector<std::string> buyers;
        for (const auto& kv : by_buyer) buyers.push_back(kv.first);
        std::sort(buyers.begin(), buyers.end(), [&](const std::string& a, const std::string& b) {
            return buyer_score[a] > buyer_score[b];
        });
        for (const auto& b : buyers) {
            double chk = 0, good = 0, rej = 0, alt = 0, spot = 0, rb = 0, ab = 0, def = 0;
            for (const auto* r : by_buyer[b]) {
                chk += r->checked; good += r->good; rej += r->reject; alt += r->alter;
                spot += r->spot; rb += r->reject_balance; ab += r->alter_balance; def += r->defects;
            }
            add_fin_row(sum_t, b, chk, good, rej, alt, spot, rb, ab, def, "");
        }
        pd.tables.push_back(std::move(sum_t));

        PreviewTable st_t;
        st_t.name = "By Style";
        st_t.headers = {"Style", "Checked", "Good", "Reject", "Alter", "Spot",
                        "Reject Balance", "Alter Balance", "Defects", "DHU %", "Reject %", "Alter %", "Pass %"};
        std::vector<std::string> styles;
        for (const auto& kv : by_style) styles.push_back(kv.first);
        std::sort(styles.begin(), styles.end(), [&](const std::string& a, const std::string& b) {
            return style_score[a] > style_score[b];
        });
        for (const auto& st : styles) {
            double chk = 0, good = 0, rej = 0, alt = 0, spot = 0, rb = 0, ab = 0, def = 0;
            for (const auto* r : by_style[st]) {
                chk += r->checked; good += r->good; rej += r->reject; alt += r->alter;
                spot += r->spot; rb += r->reject_balance; ab += r->alter_balance; def += r->defects;
            }
            add_fin_row(st_t, st, chk, good, rej, alt, spot, rb, ab, def, "");
        }
        pd.tables.push_back(std::move(st_t));

        PreviewTable dq_t;
        dq_t.name = "Data Quality";
        dq_t.headers = {"Check", "Result"};
        int zero_cnt = 0, silent_cnt = 0, diff_cnt = 0, rb_cnt = 0;
        double zero_chk = 0, silent_pcs = 0;
        for (const auto& r : finishing_rows) {
            if (r.defects == 0) { ++zero_cnt; zero_chk += r.checked; }
            if (r.defects == 0 && (r.reject + r.alter + r.spot) > 0) { ++silent_cnt; silent_pcs += r.reject + r.alter + r.spot; }
            if (r.checked != r.good + r.reject + r.alter) ++diff_cnt;
            if (r.reject_balance > r.reject) ++rb_cnt;
        }
        double zero_share = t_chk > 0 ? (100.0 * zero_chk / t_chk) : 0.0;
        dq_t.rows.push_back({{"Rows with no defects recorded", fmt_num(zero_cnt)}, ""});
        dq_t.rows.push_back({{"Share of checked pieces on those rows", fmt_num(zero_share, 1) + "%"}, ""});
        dq_t.rows.push_back({{"Rows with reject/alter/spot but no defects", fmt_num(silent_cnt)}, ""});
        dq_t.rows.push_back({{"Pieces rejected/altered/spotted on those rows", fmt_num(silent_pcs)}, ""});
        dq_t.rows.push_back({{"Rows where checked differs from good + reject + alter", fmt_num(diff_cnt)}, ""});
        dq_t.rows.push_back({{"Rows where reject balance exceeds reject", fmt_num(rb_cnt)}, ""});
        pd.tables.push_back(std::move(dq_t));

        pd.status_text = "Loaded " + std::to_string(finishing_rows.size()) + " finishing rows";
        pd.default_output_name = "finishing_dhu_report.xlsx";
    }
    pd.meta_text = period.empty() ? "Period: -" : ("Period: " + period);
    return pd;
}

void DhuReport::export_xlsx(const std::wstring& path) const {
    xlsx::WorkbookWriter wb;
    auto& summary = wb.add_sheet("Summary");
    xlsx::WriteSheet* defects_ptr = nullptr;
    if (mode == DhuMode::Sewing) defects_ptr = &wb.add_sheet("Defects");
    auto& checks = wb.add_sheet("Data Quality");
    auto& data = wb.add_sheet("Data");

    xlsx::Style head_st = make_dhu_head_style();
    xlsx::Style title_st;
    title_st.bold = true;
    title_st.font_size = 14;
    xlsx::Style sec_st;
    sec_st.bold = true;
    sec_st.font_size = 12;
    xlsx::Style per_st;
    per_st.italic = true;
    per_st.font_size = 10;

    if (mode == DhuMode::Sewing) {
        const std::vector<std::string> dheads = {"Line", "Buyer", "Style", "Checked", "Good", "Alter", "Reject", "Rectified", "Defects"};
        for (size_t c = 0; c < dheads.size(); ++c) data.set_string(1, static_cast<int>(c + 1), dheads[c], head_st);
        for (size_t i = 0; i < sewing_rows.size(); ++i) {
            int row = static_cast<int>(i + 2);
            const auto& r = sewing_rows[i];
            xlsx::Style st = make_dhu_body_style();
            xlsx::Style nst = make_dhu_body_style("#,##0");
            data.set_string(row, 1, r.line, st);
            data.set_string(row, 2, r.buyer, st);
            data.set_string(row, 3, r.style, st);
            data.set_number(row, 4, r.checked, nst);
            data.set_number(row, 5, r.good, nst);
            data.set_number(row, 6, r.alter, nst);
            data.set_number(row, 7, r.reject, nst);
            data.set_number(row, 8, r.rectified, nst);
            data.set_number(row, 9, r.defects, nst);
        }
        int last = static_cast<int>(sewing_rows.size() + 1);
        const double dw[] = {12, 18, 24, 11, 11, 10, 10, 11, 10};
        for (int c = 0; c < 9; ++c) data.set_col_width(c + 1, dw[c]);
        data.freeze_panes(2, 1);
        data.set_auto_filter("A1:I" + std::to_string(last));

        auto rng = [&](int col) {
            std::string let = xlsx::col_letter(col);
            return "Data!$" + let + "$2:$" + let + "$" + std::to_string(last);
        };
        // keys: line=1, buyer=2, checked=4, good=5, alter=6, reject=7, rectified=8, defects=9
        summary.set_string(1, 1, "Southern Garments LTD, Sewing End Line Inspection Report", title_st);
        if (!period.empty()) summary.set_string(2, 1, period, per_st);

        const std::vector<std::string> sheads = {
            "Total", "Checked", "Good", "Alter", "Reject", "Alter pending",
            "Defects", "DHU %", "Alter %", "Reject %", "Pass %"
        };
        for (size_t c = 0; c < sheads.size(); ++c) summary.set_string(3, static_cast<int>(c + 1), sheads[c], head_st);
        summary.set_string(4, 1, "All lines", make_dhu_body_style());
        summary.set_formula(4, 2, "SUM(" + rng(4) + ")", make_dhu_body_style("#,##0"));
        summary.set_formula(4, 3, "SUM(" + rng(5) + ")", make_dhu_body_style("#,##0"));
        summary.set_formula(4, 4, "SUM(" + rng(6) + ")", make_dhu_body_style("#,##0"));
        summary.set_formula(4, 5, "SUM(" + rng(7) + ")", make_dhu_body_style("#,##0"));
        summary.set_formula(4, 6, "D4-SUM(" + rng(8) + ")", make_dhu_body_style("#,##0"));
        summary.set_formula(4, 7, "SUM(" + rng(9) + ")", make_dhu_body_style("#,##0"));
        summary.set_formula(4, 8, "IF(B4=0,0,G4/B4)", make_dhu_body_style("0.00%"));
        summary.set_formula(4, 9, "IF(B4=0,0,D4/B4)", make_dhu_body_style("0.00%"));
        summary.set_formula(4, 10, "IF(B4=0,0,E4/B4)", make_dhu_body_style("0.00%"));
        summary.set_formula(4, 11, "IF(B4=0,0,C4/B4)", make_dhu_body_style("0.00%"));

        std::set<std::string> line_set;
        std::unordered_map<std::string, double> by_buyer, by_style;
        for (const auto& r : sewing_rows) {
            line_set.insert(r.line);
            by_buyer[r.buyer] += r.defects;
            by_style[r.style] += r.defects;
        }
        std::vector<std::string> lines_sorted(line_set.begin(), line_set.end());
        std::sort(lines_sorted.begin(), lines_sorted.end(), [](const std::string& a, const std::string& b) {
            char* ea = nullptr;
            char* eb = nullptr;
            long na = std::strtol(a.c_str(), &ea, 10);
            long nb = std::strtol(b.c_str(), &eb, 10);
            if (ea != a.c_str() && eb != b.c_str() && na != nb) return na < nb;
            return a < b;
        });
        std::vector<std::string> buyers_sorted, styles_sorted;
        for (const auto& kv : by_buyer) buyers_sorted.push_back(kv.first);
        std::sort(buyers_sorted.begin(), buyers_sorted.end(), [&](const std::string& a, const std::string& b) {
            return by_buyer[a] > by_buyer[b];
        });
        for (const auto& kv : by_style) styles_sorted.push_back(kv.first);
        std::sort(styles_sorted.begin(), styles_sorted.end(), [&](const std::string& a, const std::string& b) {
            return by_style[a] > by_style[b];
        });

        auto write_grouped = [&](int top, const std::string& label, int key_col, const std::vector<std::string>& items) -> int {
            std::vector<std::string> gh = {label, "Checked", "Good", "Alter", "Reject", "Alter pending",
                                           "Defects", "DHU %", "Alter %", "Reject %", "Pass %"};
            for (size_t c = 0; c < gh.size(); ++c) summary.set_string(top, static_cast<int>(c + 1), gh[c], head_st);
            std::string kr = rng(key_col);
            for (size_t idx = 0; idx < items.size(); ++idx) {
                int r = top + 1 + static_cast<int>(idx);
                std::string ref = "$A" + std::to_string(r);
                std::string rs = std::to_string(r);
                auto sumif = [&](int col) { return "SUMIFS(" + rng(col) + "," + kr + "," + ref + ")"; };
                summary.set_string(r, 1, items[idx], make_dhu_body_style());
                summary.set_formula(r, 2, sumif(4), make_dhu_body_style("#,##0"));
                summary.set_formula(r, 3, sumif(5), make_dhu_body_style("#,##0"));
                summary.set_formula(r, 4, sumif(6), make_dhu_body_style("#,##0"));
                summary.set_formula(r, 5, sumif(7), make_dhu_body_style("#,##0"));
                summary.set_formula(r, 6, sumif(6) + "-" + sumif(8), make_dhu_body_style("#,##0"));
                summary.set_formula(r, 7, sumif(9), make_dhu_body_style("#,##0"));
                summary.set_formula(r, 8, "IF(B" + rs + "=0,0,G" + rs + "/B" + rs + ")", make_dhu_body_style("0.00%"));
                summary.set_formula(r, 9, "IF(B" + rs + "=0,0,D" + rs + "/B" + rs + ")", make_dhu_body_style("0.00%"));
                summary.set_formula(r, 10, "IF(B" + rs + "=0,0,E" + rs + "/B" + rs + ")", make_dhu_body_style("0.00%"));
                summary.set_formula(r, 11, "IF(B" + rs + "=0,0,C" + rs + "/B" + rs + ")", make_dhu_body_style("0.00%"));
            }
            return top + static_cast<int>(items.size());
        };

        summary.set_string(6, 1, "By line", sec_st);
        int end = write_grouped(7, "Line", 1, lines_sorted);
        summary.set_string(end + 2, 1, "By buyer", sec_st);
        end = write_grouped(end + 3, "Buyer", 2, buyers_sorted);
        summary.set_string(end + 2, 1, "By style", sec_st);
        write_grouped(end + 3, "Style", 3, styles_sorted);
        const double sw[] = {24, 13, 13, 11, 11, 14, 11, 10, 10, 10, 10};
        for (int c = 0; c < 11; ++c) summary.set_col_width(c + 1, sw[c]);

        // Defects Pareto
        auto& defects = *defects_ptr;
        const std::vector<std::string> pheads = {"Defect type", "Count", "Share", "Cumulative"};
        for (size_t c = 0; c < pheads.size(); ++c) defects.set_string(1, static_cast<int>(c + 1), pheads[c], head_st);
        std::vector<std::pair<std::string, double>> ranked;
        for (const auto& kv : defect_totals) if (kv.second > 0) ranked.push_back(kv);
        std::sort(ranked.begin(), ranked.end(), [](const auto& a, const auto& b) { return a.second > b.second; });
        int n = static_cast<int>(ranked.size() + 1);
        for (size_t idx = 0; idx < ranked.size(); ++idx) {
            int r = static_cast<int>(idx + 2);
            defects.set_string(r, 1, ranked[idx].first, make_dhu_body_style());
            defects.set_number(r, 2, ranked[idx].second, make_dhu_body_style("#,##0"));
            defects.set_formula(r, 3, "IF(SUM($B$2:$B$" + std::to_string(n) + ")=0,0,B" + std::to_string(r) + "/SUM($B$2:$B$" + std::to_string(n) + "))", make_dhu_body_style("0.0%"));
            defects.set_formula(r, 4, "SUM($C$2:C" + std::to_string(r) + ")", make_dhu_body_style("0.0%"));
        }
        defects.set_col_width(1, 36); defects.set_col_width(2, 11); defects.set_col_width(3, 10); defects.set_col_width(4, 12);
        defects.freeze_panes(2, 1);
        defects.set_fit_to_page(1, 0);

        // Data Quality
        int zero_cnt = 0, silent_cnt = 0, diff_cnt = 0, rect_cnt = 0;
        double zero_chk = 0, silent_pcs = 0, t_chk = 0;
        for (const auto& r : sewing_rows) {
            t_chk += r.checked;
            if (r.defects == 0) { ++zero_cnt; zero_chk += r.checked; }
            if (r.defects == 0 && (r.alter + r.reject) > 0) { ++silent_cnt; silent_pcs += r.alter + r.reject; }
            if (r.checked != r.good + r.alter + r.reject) ++diff_cnt;
            if (r.rectified > r.alter) ++rect_cnt;
        }
        checks.set_string(1, 1, "Check", head_st);
        checks.set_string(1, 2, "Result", head_st);
        checks.set_string(2, 1, "Rows with no defects recorded", make_dhu_body_style());
        checks.set_number(2, 2, zero_cnt, make_dhu_body_style("#,##0"));
        checks.set_string(3, 1, "Share of checked pieces on those rows", make_dhu_body_style());
        checks.set_number(3, 2, t_chk > 0 ? zero_chk / t_chk : 0.0, make_dhu_body_style("0.0%"));
        checks.set_string(4, 1, "Rows with alter/reject but no defects", make_dhu_body_style());
        checks.set_number(4, 2, silent_cnt, make_dhu_body_style("#,##0"));
        checks.set_string(5, 1, "Pieces altered/rejected on those rows", make_dhu_body_style());
        checks.set_number(5, 2, silent_pcs, make_dhu_body_style("#,##0"));
        checks.set_string(6, 1, "Rows where checked differs from good + alter + reject", make_dhu_body_style());
        checks.set_number(6, 2, diff_cnt, make_dhu_body_style("#,##0"));
        checks.set_string(7, 1, "Rows where rectified exceeds altered", make_dhu_body_style());
        checks.set_number(7, 2, rect_cnt, make_dhu_body_style("#,##0"));
        checks.set_col_width(1, 55);
        checks.set_col_width(2, 14);
    } else {
        const std::vector<std::string> dheads = {
            "SL No", "Buyer", "Style", "Checked", "Good", "Reject", "Alter", "Spot",
            "Alter Replace", "Reject Replace", "Reject Balance", "Alter Balance", "Defects"
        };
        for (size_t c = 0; c < dheads.size(); ++c) data.set_string(1, static_cast<int>(c + 1), dheads[c], head_st);
        for (size_t i = 0; i < finishing_rows.size(); ++i) {
            int row = static_cast<int>(i + 2);
            const auto& r = finishing_rows[i];
            xlsx::Style st = make_dhu_body_style();
            xlsx::Style nst = make_dhu_body_style("#,##0");
            data.set_string(row, 1, r.sl, st);
            data.set_string(row, 2, r.buyer, st);
            data.set_string(row, 3, r.style, st);
            data.set_number(row, 4, r.checked, nst);
            data.set_number(row, 5, r.good, nst);
            data.set_number(row, 6, r.reject, nst);
            data.set_number(row, 7, r.alter, nst);
            data.set_number(row, 8, r.spot, nst);
            data.set_number(row, 9, r.alter_replace, nst);
            data.set_number(row, 10, r.reject_replace, nst);
            data.set_number(row, 11, r.reject_balance, nst);
            data.set_number(row, 12, r.alter_balance, nst);
            data.set_number(row, 13, r.defects, nst);
        }
        int last = static_cast<int>(finishing_rows.size() + 1);
        const double dw[] = {8, 18, 24, 11, 11, 10, 10, 10, 13, 14, 14, 13, 10};
        for (int c = 0; c < 13; ++c) data.set_col_width(c + 1, dw[c]);
        data.freeze_panes(2, 1);
        data.set_auto_filter("A1:M" + std::to_string(last));

        auto rng = [&](int col) {
            std::string let = xlsx::col_letter(col);
            return "Data!$" + let + "$2:$" + let + "$" + std::to_string(last);
        };
        summary.set_string(1, 1, "Southern Garments LTD, Finishing Inspection Report", title_st);
        if (!period.empty()) summary.set_string(2, 1, period, per_st);

        const std::vector<std::string> sheads = {
            "Total", "Checked", "Good", "Reject", "Alter", "Spot",
            "Reject Balance", "Alter Balance", "Defects", "DHU %", "Reject %", "Alter %", "Pass %"
        };
        for (size_t c = 0; c < sheads.size(); ++c) summary.set_string(3, static_cast<int>(c + 1), sheads[c], head_st);
        summary.set_string(4, 1, "All buyers", make_dhu_body_style());
        const int sum_cols[] = {4, 5, 6, 7, 8, 11, 12, 13};
        for (int i = 0; i < 8; ++i) summary.set_formula(4, i + 2, "SUM(" + rng(sum_cols[i]) + ")", make_dhu_body_style("#,##0"));
        summary.set_formula(4, 10, "IF(B4=0,0,I4/B4)", make_dhu_body_style("0.00%"));
        summary.set_formula(4, 11, "IF(B4=0,0,D4/B4)", make_dhu_body_style("0.00%"));
        summary.set_formula(4, 12, "IF(B4=0,0,E4/B4)", make_dhu_body_style("0.00%"));
        summary.set_formula(4, 13, "IF(B4=0,0,C4/B4)", make_dhu_body_style("0.00%"));

        std::unordered_map<std::string, double> by_buyer, by_style;
        for (const auto& r : finishing_rows) {
            by_buyer[r.buyer] += r.defects + r.reject;
            by_style[r.style] += r.defects + r.reject;
        }
        std::vector<std::string> buyers, styles;
        for (const auto& kv : by_buyer) buyers.push_back(kv.first);
        std::sort(buyers.begin(), buyers.end(), [&](const std::string& a, const std::string& b) {
            return by_buyer[a] > by_buyer[b];
        });
        for (const auto& kv : by_style) styles.push_back(kv.first);
        std::sort(styles.begin(), styles.end(), [&](const std::string& a, const std::string& b) {
            return by_style[a] > by_style[b];
        });

        auto write_fin_grouped = [&](int top, const std::string& label, int key_col, const std::vector<std::string>& items) -> int {
            const std::vector<std::string> bheads = {
                label, "Checked", "Good", "Reject", "Alter", "Spot",
                "Reject Balance", "Alter Balance", "Defects", "DHU %", "Reject %", "Alter %", "Pass %"
            };
            for (size_t c = 0; c < bheads.size(); ++c) summary.set_string(top, static_cast<int>(c + 1), bheads[c], head_st);
            for (size_t idx = 0; idx < items.size(); ++idx) {
                int r = top + 1 + static_cast<int>(idx);
                std::string ref = "$A" + std::to_string(r);
                std::string rs = std::to_string(r);
                summary.set_string(r, 1, items[idx], make_dhu_body_style());
                for (int i = 0; i < 8; ++i) {
                    summary.set_formula(r, i + 2, "SUMIFS(" + rng(sum_cols[i]) + "," + rng(key_col) + "," + ref + ")", make_dhu_body_style("#,##0"));
                }
                summary.set_formula(r, 10, "IF(B" + rs + "=0,0,I" + rs + "/B" + rs + ")", make_dhu_body_style("0.00%"));
                summary.set_formula(r, 11, "IF(B" + rs + "=0,0,D" + rs + "/B" + rs + ")", make_dhu_body_style("0.00%"));
                summary.set_formula(r, 12, "IF(B" + rs + "=0,0,E" + rs + "/B" + rs + ")", make_dhu_body_style("0.00%"));
                summary.set_formula(r, 13, "IF(B" + rs + "=0,0,C" + rs + "/B" + rs + ")", make_dhu_body_style("0.00%"));
            }
            return top + static_cast<int>(items.size());
        };

        summary.set_string(6, 1, "By buyer", sec_st);
        int fin_end = write_fin_grouped(7, "Buyer", 2, buyers);
        summary.set_string(fin_end + 2, 1, "By style", sec_st);
        write_fin_grouped(fin_end + 3, "Style", 3, styles);
        const double sw[] = {24, 13, 13, 10, 10, 10, 14, 14, 10, 10, 10, 10, 10};
        for (int c = 0; c < 13; ++c) summary.set_col_width(c + 1, sw[c]);

        int zero_cnt = 0, silent_cnt = 0, diff_cnt = 0, rb_cnt = 0;
        double zero_chk = 0, silent_pcs = 0, t_chk = 0;
        for (const auto& r : finishing_rows) {
            t_chk += r.checked;
            if (r.defects == 0) { ++zero_cnt; zero_chk += r.checked; }
            if (r.defects == 0 && (r.reject + r.alter + r.spot) > 0) { ++silent_cnt; silent_pcs += r.reject + r.alter + r.spot; }
            if (r.checked != r.good + r.reject + r.alter) ++diff_cnt;
            if (r.reject_balance > r.reject) ++rb_cnt;
        }
        checks.set_string(1, 1, "Check", head_st);
        checks.set_string(1, 2, "Result", head_st);
        checks.set_string(2, 1, "Rows with no defects recorded", make_dhu_body_style());
        checks.set_number(2, 2, zero_cnt, make_dhu_body_style("#,##0"));
        checks.set_string(3, 1, "Share of checked pieces on those rows", make_dhu_body_style());
        checks.set_number(3, 2, t_chk > 0 ? zero_chk / t_chk : 0.0, make_dhu_body_style("0.0%"));
        checks.set_string(4, 1, "Rows with reject/alter/spot but no defects", make_dhu_body_style());
        checks.set_number(4, 2, silent_cnt, make_dhu_body_style("#,##0"));
        checks.set_string(5, 1, "Pieces rejected/altered/spotted on those rows", make_dhu_body_style());
        checks.set_number(5, 2, silent_pcs, make_dhu_body_style("#,##0"));
        checks.set_string(6, 1, "Rows where checked differs from good + reject + alter", make_dhu_body_style());
        checks.set_number(6, 2, diff_cnt, make_dhu_body_style("#,##0"));
        checks.set_string(7, 1, "Rows where reject balance exceeds reject", make_dhu_body_style());
        checks.set_number(7, 2, rb_cnt, make_dhu_body_style("#,##0"));
        checks.set_col_width(1, 55);
        checks.set_col_width(2, 14);
    }

    summary.set_fit_to_page(1, 0);
    checks.set_fit_to_page(1, 0);
    wb.save(path);
}

// ============================================================================
// 3. STORE REPORT
// ============================================================================

namespace {

const std::vector<std::pair<std::string, std::string>>& store_tracked() {
    static const std::vector<std::pair<std::string, std::string>> v = {
        {"Issue Return Qty", "issuereturnqty"},
        {"Receive Return Qty", "receivereturnqty"},
        {"Replace Qty", "replaceqty"},
        {"Replace-Return Qty", "replacereturnqty"},
    };
    return v;
}

const std::vector<std::pair<std::string, std::vector<std::string>>>& store_detail_fields() {
    static const std::vector<std::pair<std::string, std::vector<std::string>>> v = {
        {"Trans. Ref.", {"transref"}},
        {"Prod. ID", {"prodid"}},
        {"Date", {"transdate"}},
        {"Store", {"storename"}},
        {"Category", {"category"}},
        {"Group", {"groupname", "itemgroup", "itemsubgroup"}},
        {"Item Description", {"itemdescription", "description", "itemdesc"}},
        {"UOM", {"uom"}},
        {"Issue Qty", {"issueqty"}},
        {"Amount (TK)", {"amounttk"}},
        {"Amount (USD)", {"amountusd"}},
        {"Actual Amt", {"actualamt"}},
        {"Amount", {"amount"}},
        {"Department", {"department"}},
    };
    return v;
}

int find_store_col(const std::vector<std::string>& headers, const std::vector<std::string>& keys) {
    for (size_t i = 0; i < headers.size(); ++i) {
        std::string n = norm_alnum(headers[i]);
        for (const auto& k : keys) if (n == k) return static_cast<int>(i);
    }
    return -1;
}

bool parse_dmy_date(const xlsx::CellValue& cell, int& y, int& m, int& d) {
    if (cell.is_date && cell.kind == xlsx::CellValue::Kind::Number && cell.number >= 1.0) {
        std::tm tm{};
        tm.tm_year = 1899 - 1900;
        tm.tm_mon = 11;
        tm.tm_mday = 30 + static_cast<int>(cell.number);
        std::mktime(&tm);
        y = tm.tm_year + 1900;
        m = tm.tm_mon + 1;
        d = tm.tm_mday;
        return true;
    }
    std::string s = trim(cell.as_string());
    int a = 0, b = 0, c = 0;
    if (std::sscanf(s.c_str(), "%d/%d/%d", &a, &b, &c) == 3 ||
        std::sscanf(s.c_str(), "%d-%d-%d", &a, &b, &c) == 3) {
        if (a > 1900) { y = a; m = b; d = c; }
        else { d = a; m = b; y = c; }
        return y > 1900 && m >= 1 && m <= 12 && d >= 1 && d <= 31;
    }
    return false;
}

std::string describe_uom_totals(const std::vector<std::pair<std::string, double>>& totals) {
    std::string out;
    for (const auto& kv : totals) {
        if (kv.second != 0.0) {
            if (!out.empty()) out += "; ";
            out += kv.first + ": " + fmt_smart(kv.second);
        }
    }
    return out.empty() ? "0 in each UOM" : out;
}

bool number_matches(double left, double right) {
    return std::abs(left - right) <= std::max(0.005, std::abs(left) * 1e-6);
}

struct StoreBuilt {
    std::vector<std::string> sum_headers, det_headers, chk_headers;
    std::vector<std::vector<xlsx::CellValue>> sum_rows, det_rows, chk_rows;
};

StoreBuilt build_store_tables(const StoreReport& rep) {
    StoreBuilt out;
    out.sum_headers = {"Section", "Block", "UOM", "Lines"};
    for (const auto& tq : store_tracked()) {
        out.sum_headers.push_back(tq.first);
        out.sum_headers.push_back(tq.first + " non-zero lines");
    }
    out.det_headers = {"Section", "Block"};
    for (const auto& df : store_detail_fields()) out.det_headers.push_back(df.first);
    for (const auto& tq : store_tracked()) out.det_headers.push_back(tq.first);
    out.chk_headers = {"Section", "Block", "Quantity", "Line sum by UOM", "Report total", "Status"};

    for (const auto& tbl : rep.tables) {
        int uom_col = find_store_col(tbl.header, {"uom"});
        std::vector<int> qcols;
        for (const auto& tq : store_tracked()) qcols.push_back(find_store_col(tbl.header, {tq.second}));

        auto row_uom = [&](const std::vector<xlsx::CellValue>& r) -> std::string {
            if (uom_col < 0) return "(UOM not stated)";
            std::string u = trim(cell_text(r, static_cast<size_t>(uom_col)));
            return u.empty() ? "(blank)" : u;
        };

        auto group_by_uom = [&](const std::vector<const std::vector<xlsx::CellValue>*>& rlist, int qcol) {
            std::vector<std::pair<std::string, double>> res;
            std::unordered_map<std::string, size_t> pos;
            for (const auto* r : rlist) {
                std::string u = row_uom(*r);
                double val = qcol >= 0 ? cell_num_loose(*r, static_cast<size_t>(qcol)) : 0.0;
                auto it = pos.find(u);
                if (it == pos.end()) {
                    pos[u] = res.size();
                    res.push_back({u, val});
                } else {
                    res[it->second].second += val;
                }
            }
            return res;
        };

        std::vector<const std::vector<xlsx::CellValue>*> all_ptrs;
        for (const auto& r : tbl.rows) all_ptrs.push_back(&r);

        // Checks
        for (size_t qi = 0; qi < store_tracked().size(); ++qi) {
            const std::string& qname = store_tracked()[qi].first;
            int qcol = qcols[qi];
            xlsx::CellValue c_sec{xlsx::CellValue::Kind::String, tbl.section, 0.0, false};
            xlsx::CellValue c_blk{xlsx::CellValue::Kind::String, tbl.label(), 0.0, false};
            xlsx::CellValue c_qn{xlsx::CellValue::Kind::String, qname, 0.0, false};

            if (qcol < 0) {
                out.chk_rows.push_back({c_sec, c_blk, c_qn,
                                        {xlsx::CellValue::Kind::Number, "0", 0.0, false},
                                        {xlsx::CellValue::Kind::Number, "0", 0.0, false},
                                        {xlsx::CellValue::Kind::String, "NO COLUMN", 0.0, false}});
                continue;
            }

            auto totals_by_uom = group_by_uom(all_ptrs, qcol);
            std::string sum_str = describe_uom_totals(totals_by_uom);
            if (!tbl.has_total) {
                out.chk_rows.push_back({c_sec, c_blk, c_qn,
                                        {xlsx::CellValue::Kind::String, sum_str, 0.0, false},
                                        {xlsx::CellValue::Kind::Number, "0", 0.0, false},
                                        {xlsx::CellValue::Kind::String, "NO TOTAL ROW", 0.0, false}});
                continue;
            }

            std::vector<double> active_totals;
            for (const auto& kv : totals_by_uom) if (kv.second != 0.0) active_totals.push_back(kv.second);
            std::vector<double> report_vals;
            for (const auto& tv : tbl.total_row) if (tv.kind == xlsx::CellValue::Kind::Number) report_vals.push_back(tv.number);

            if (active_totals.size() > 1) {
                std::string rt;
                for (size_t i = 0; i < report_vals.size(); ++i) {
                    if (i > 0) rt += ", ";
                    rt += fmt_smart(report_vals[i]);
                }
                if (rt.empty()) rt = "none";
                out.chk_rows.push_back({c_sec, c_blk, c_qn,
                                        {xlsx::CellValue::Kind::String, sum_str, 0.0, false},
                                        {xlsx::CellValue::Kind::String, rt, 0.0, false},
                                        {xlsx::CellValue::Kind::String, "NOT COMPARABLE (multiple non-zero UOMs)", 0.0, false}});
                continue;
            }

            double line_total = active_totals.empty() ? 0.0 : active_totals[0];
            std::vector<double> matching;
            if (static_cast<size_t>(qcol) < tbl.total_row.size() &&
                tbl.total_row[static_cast<size_t>(qcol)].kind == xlsx::CellValue::Kind::Number &&
                number_matches(line_total, tbl.total_row[static_cast<size_t>(qcol)].number)) {
                matching.push_back(tbl.total_row[static_cast<size_t>(qcol)].number);
            } else {
                for (double rv : report_vals) if (number_matches(line_total, rv)) matching.push_back(rv);
            }

            std::string status = matching.empty() ? "MISMATCH" : "OK";
            const auto& chosen = matching.empty() ? report_vals : matching;
            std::string rt;
            for (size_t i = 0; i < chosen.size(); ++i) {
                if (i > 0) rt += ", ";
                rt += fmt_smart(chosen[i]);
            }
            if (rt.empty()) rt = "no numeric totals";

            out.chk_rows.push_back({c_sec, c_blk, c_qn,
                                    {xlsx::CellValue::Kind::String, sum_str, 0.0, false},
                                    {xlsx::CellValue::Kind::String, rt, 0.0, false},
                                    {xlsx::CellValue::Kind::String, status, 0.0, false}});
        }

        // Summary grouped by UOM
        std::vector<std::pair<std::string, std::vector<const std::vector<xlsx::CellValue>*>>> uom_groups;
        std::unordered_map<std::string, size_t> uom_pos;
        for (const auto* r : all_ptrs) {
            std::string u = row_uom(*r);
            auto it = uom_pos.find(u);
            if (it == uom_pos.end()) {
                uom_pos[u] = uom_groups.size();
                uom_groups.push_back({u, {r}});
            } else {
                uom_groups[it->second].second.push_back(r);
            }
        }
        if (uom_groups.empty()) uom_groups.push_back({"", {}});

        for (const auto& ug : uom_groups) {
            std::vector<xlsx::CellValue> srow;
            srow.push_back({xlsx::CellValue::Kind::String, tbl.section, 0.0, false});
            srow.push_back({xlsx::CellValue::Kind::String, tbl.label(), 0.0, false});
            srow.push_back({xlsx::CellValue::Kind::String, ug.first, 0.0, false});
            srow.push_back({xlsx::CellValue::Kind::Number, fmt_num(static_cast<double>(ug.second.size())), static_cast<double>(ug.second.size()), false});

            for (size_t qi = 0; qi < store_tracked().size(); ++qi) {
                int qcol = qcols[qi];
                if (qcol < 0) {
                    srow.push_back({xlsx::CellValue::Kind::Number, "0", 0.0, false});
                    srow.push_back({xlsx::CellValue::Kind::Number, "0", 0.0, false});
                    continue;
                }
                double sum = 0.0;
                int nz = 0;
                for (const auto* r : ug.second) {
                    double v = cell_num_loose(*r, static_cast<size_t>(qcol));
                    sum += v;
                    if (v != 0.0) ++nz;
                }
                if (store_tracked()[qi].first == "Issue Return Qty") {
                    srow.push_back({xlsx::CellValue::Kind::Number, fmt_smart(sum), sum, false});
                } else {
                    std::string desc = describe_uom_totals(group_by_uom(ug.second, qcol));
                    srow.push_back({xlsx::CellValue::Kind::String, desc, 0.0, false});
                }
                srow.push_back({xlsx::CellValue::Kind::Number, fmt_num(nz), static_cast<double>(nz), false});
            }
            out.sum_rows.push_back(std::move(srow));
        }

        // Detail rows with any non-zero tracked quantity
        for (const auto& r : tbl.rows) {
            bool any_nz = false;
            for (int qcol : qcols) {
                if (qcol >= 0 && cell_num_loose(r, static_cast<size_t>(qcol)) != 0.0) { any_nz = true; break; }
            }
            if (!any_nz) continue;

            std::vector<xlsx::CellValue> drow;
            drow.push_back({xlsx::CellValue::Kind::String, tbl.section, 0.0, false});
            drow.push_back({xlsx::CellValue::Kind::String, tbl.label(), 0.0, false});

            auto push_src = [&](int col) {
                if (col < 0 || static_cast<size_t>(col) >= r.size() || r[static_cast<size_t>(col)].is_empty()) {
                    drow.push_back({xlsx::CellValue::Kind::Number, "0", 0.0, false});
                } else {
                    const auto& c = r[static_cast<size_t>(col)];
                    if (c.kind == xlsx::CellValue::Kind::String && trim(c.text).empty()) {
                        drow.push_back({xlsx::CellValue::Kind::Number, "0", 0.0, false});
                    } else {
                        drow.push_back(c);
                    }
                }
            };
            for (const auto& df : store_detail_fields()) push_src(find_store_col(tbl.header, df.second));
            for (int qcol : qcols) push_src(qcol);
            out.det_rows.push_back(std::move(drow));
        }
    }
    return out;
}

} // namespace

StoreReport StoreReport::load(const std::wstring& path, const std::string& sheet_name) {
    auto wb = xlsx::WorkbookReader::load(path);
    const auto& sh = sheet_name.empty() ? wb.sheet(0) : wb.sheet_by_name(sheet_name);

    StoreReport rep;
    rep.sheet_names = wb.sheet_names();
    rep.sheet_name = sh.name;
    std::string section = "Report", sub = "Order Item";
    StoreTable* current = nullptr;

    for (size_t ridx = 0; ridx < sh.rows.size(); ++ridx) {
        const auto& row = sh.rows[ridx];
        std::vector<const xlsx::CellValue*> non_empty;
        for (const auto& c : row) if (!c.is_empty()) non_empty.push_back(&c);
        if (non_empty.empty()) continue;

        const xlsx::CellValue* first = row.empty() ? nullptr : &row[0];
        bool first_is_str = first && first->kind == xlsx::CellValue::Kind::String;
        std::string first_text = first_is_str ? trim(first->text) : "";
        bool first_is_num = first && first->kind == xlsx::CellValue::Kind::Number;

        bool has_total_label = false;
        for (const auto& c : row) {
            if (c.kind == xlsx::CellValue::Kind::String && trim(c.text) == "Total:") {
                has_total_label = true;
                break;
            }
        }
        bool all_nums = !non_empty.empty();
        for (const auto* c : non_empty) {
            if (c->kind != xlsx::CellValue::Kind::Number) { all_nums = false; break; }
        }

        if (first_is_str && first_text == "SL") {
            int last = 0;
            for (size_t i = 0; i < row.size(); ++i) if (!row[i].is_empty()) last = static_cast<int>(i);
            std::unordered_map<std::string, int> seen;
            std::vector<std::string> headers;
            for (int i = 0; i <= last; ++i) {
                std::string name = row[static_cast<size_t>(i)].is_empty()
                    ? ("(col " + std::to_string(i + 1) + ")")
                    : trim(row[static_cast<size_t>(i)].as_string());
                int cnt = ++seen[name];
                headers.push_back(cnt == 1 ? name : (name + "." + std::to_string(cnt - 1)));
            }
            StoreTable tbl;
            tbl.section = section;
            tbl.sub = sub;
            tbl.header = std::move(headers);
            tbl.header_row = static_cast<int>(ridx + 1);
            rep.tables.push_back(std::move(tbl));
            current = &rep.tables.back();
        } else if (has_total_label) {
            if (current) {
                current->has_total = true;
                current->total_row = row;
                current = nullptr;
            }
        } else if (current && !current->rows.empty() && non_empty.size() < current->header.size() && all_nums) {
            current->has_total = true;
            current->total_row = row;
            current = nullptr;
        } else if (first_is_num && current) {
            current->rows.push_back(row);
        } else if (first_is_str && starts_with(first_text, "Company Name")) {
            size_t pos = first_text.find(':');
            rep.company = pos == std::string::npos ? first_text : trim(first_text.substr(pos + 1));
        } else if (first_is_str && non_empty.size() == 1) {
            std::string low = to_lower(first_text);
            if (starts_with(low, "non order")) {
                sub = "Non Order Item";
                current = nullptr;
            } else if (ends_with(first_text, ":")) {
                section = trim(first_text.substr(0, first_text.size() - 1));
                sub = "Order Item";
                current = nullptr;
            } else if (low.find("report") != std::string::npos && rep.title.empty()) {
                rep.title = first_text;
            }
        }
    }

    // Compute report_sheet_date
    std::set<int> date_keys;
    std::unordered_map<int, std::string> date_strs;
    for (const auto& tbl : rep.tables) {
        int dcol = find_store_col(tbl.header, {"transdate"});
        if (dcol < 0) continue;
        for (const auto& r : tbl.rows) {
            if (static_cast<size_t>(dcol) >= r.size()) continue;
            int y = 0, m = 0, d = 0;
            if (parse_dmy_date(r[static_cast<size_t>(dcol)], y, m, d)) {
                int key = y * 10000 + m * 100 + d;
                date_keys.insert(key);
                char buf[32];
                std::snprintf(buf, sizeof(buf), "%02d/%02d/%04d", d, m, y);
                date_strs[key] = buf;
            }
        }
    }
    if (date_keys.empty()) rep.sheet_date = "0";
    else if (date_keys.size() == 1) rep.sheet_date = date_strs[*date_keys.begin()];
    else rep.sheet_date = date_strs[*date_keys.begin()] + " to " + date_strs[*date_keys.rbegin()];

    return rep;
}

PreviewData StoreReport::build_preview() const {
    auto built = build_store_tables(*this);
    PreviewData pd;
    pd.sheet_names = sheet_names;

    auto to_preview = [](const std::string& name, const std::vector<std::string>& hdrs,
                         const std::vector<std::vector<xlsx::CellValue>>& rows) {
        PreviewTable pt;
        pt.name = name;
        pt.headers = hdrs;
        for (const auto& r : rows) {
            PreviewRow pr;
            for (const auto& c : r) {
                if (c.is_date && c.kind == xlsx::CellValue::Kind::Number) {
                    pr.cells.push_back(xlsx::format_excel_serial_dmy(c.number));
                } else if (c.kind == xlsx::CellValue::Kind::Number) {
                    pr.cells.push_back(fmt_smart(c.number));
                } else {
                    pr.cells.push_back(c.as_string());
                }
            }
            pt.rows.push_back(std::move(pr));
        }
        return pt;
    };

    pd.tables.push_back(to_preview("Summary", built.sum_headers, built.sum_rows));
    pd.tables.push_back(to_preview("Detail", built.det_headers, built.det_rows));
    pd.tables.push_back(to_preview("Checks", built.chk_headers, built.chk_rows));
    pd.status_text = "Loaded " + std::to_string(built.sum_rows.size()) + " summary, " +
                     std::to_string(built.det_rows.size()) + " detail rows";
    pd.meta_text = "Sheet: " + sheet_name + " | Date: " + sheet_date;
    pd.default_output_name = "store_report_summary.xlsx";
    return pd;
}

void StoreReport::export_xlsx(const std::wstring& path) const {
    auto built = build_store_tables(*this);
    xlsx::WorkbookWriter wb;

    auto write_simple = [&](const std::string& name, const std::vector<std::string>& hdrs,
                            const std::vector<std::vector<xlsx::CellValue>>& rows, int start_row, bool borders) {
        auto& ws = wb.add_sheet(name);
        xlsx::Style hst;
        hst.font_name = "Arial";
        hst.bold = true;
        hst.fill_color = "D9E1F2";
        hst.border_thin = borders;

        xlsx::Style bst;
        bst.font_name = "Arial";
        bst.border_thin = borders;

        int date_col = -1;
        for (size_t c = 0; c < hdrs.size(); ++c) {
            ws.set_string(start_row, static_cast<int>(c + 1), hdrs[c], hst);
            if (hdrs[c] == "Date") date_col = static_cast<int>(c + 1);
        }
        for (size_t r = 0; r < rows.size(); ++r) {
            int er = start_row + 1 + static_cast<int>(r);
            for (size_t c = 0; c < hdrs.size(); ++c) {
                int col = static_cast<int>(c + 1);
                const auto& val = rows[r][c];
                xlsx::Style st = bst;
                if (col == date_col && name == "Detail") st.num_fmt = "dd/mm/yyyy";
                if (val.kind == xlsx::CellValue::Kind::Number) {
                    ws.set_number(er, col, val.number, st);
                } else {
                    ws.set_string(er, col, val.as_string(), st);
                }
            }
        }
        for (size_t c = 0; c < hdrs.size(); ++c) {
            size_t mx = hdrs[c].size();
            for (const auto& r : rows) {
                size_t len = r[c].as_string().size();
                if (len > mx) mx = len;
            }
            double w = std::min(std::max(static_cast<double>(mx + 2), 10.0), 60.0);
            ws.set_col_width(static_cast<int>(c + 1), w);
        }
        ws.freeze_panes(start_row + 1, 1);
        return &ws;
    };

    write_simple("Summary", built.sum_headers, built.sum_rows, 1, false);
    auto* det = write_simple("Detail", built.det_headers, built.det_rows, 4, true);
    int last_col = std::max(1, static_cast<int>(built.det_headers.size()));
    int last_table_row = 4 + static_cast<int>(built.det_rows.size());
    int footer_row = last_table_row + 2;
    det->merge_cells(1, 1, 1, last_col);
    det->merge_cells(2, 1, 2, last_col);
    det->merge_cells(footer_row, 1, footer_row, last_col);

    xlsx::Style t1;
    t1.font_name = "Arial"; t1.bold = true; t1.font_size = 16; t1.h_align = "center";
    det->set_string(1, 1, "SGL Store Return Report", t1);

    xlsx::Style t2;
    t2.font_name = "Arial"; t2.italic = true; t2.h_align = "center";
    det->set_string(2, 1, "Date: " + sheet_date, t2);

    xlsx::Style t3;
    t3.font_name = "Arial"; t3.italic = true; t3.wrap_text = true;
    det->set_string(footer_row, 1, "Data collected from Logic ERP Date Wise Item Receive and Issue Multi Category Report", t3);

    write_simple("Checks", built.chk_headers, built.chk_rows, 1, false);
    wb.save(path);
}

// ============================================================================
// 4. SHIPMENT REPORT
// ============================================================================

namespace {

ShipDate parse_ship_date(const xlsx::CellValue& cv) {
    if (cv.kind == xlsx::CellValue::Kind::Number) {
        double serial = cv.number;
        if (!std::isfinite(serial) || serial < 1.0) return {};
        std::tm tm{};
        tm.tm_year = 1899 - 1900;
        tm.tm_mon = 11;
        tm.tm_mday = 30 + static_cast<int>(serial);
        std::mktime(&tm);
        return {tm.tm_year + 1900, tm.tm_mon + 1, tm.tm_mday, true};
    }
    std::string s = trim(cv.as_string());
    int d = 0, m = 0, y = 0;
    if (std::sscanf(s.c_str(), "%d-%d-%d", &d, &m, &y) == 3) {
        return {y, m, d, false};
    }
    char* endp = nullptr;
    double serial = std::strtod(s.c_str(), &endp);
    if (endp != s.c_str() && *endp == '\0' && std::isfinite(serial) && serial >= 1.0) {
        std::tm tm{};
        tm.tm_year = 1899 - 1900;
        tm.tm_mon = 11;
        tm.tm_mday = 30 + static_cast<int>(serial);
        std::mktime(&tm);
        return {tm.tm_year + 1900, tm.tm_mon + 1, tm.tm_mday, true};
    }
    return {};
}

struct ShipBreakdown {
    std::string title;
    std::string sheet_name;
    bool has_total = true;
    std::vector<std::pair<std::string, ShipSummary>> entries;
};

struct ShipComputed {
    ShipSummary overall;
    size_t order_count = 0;
    size_t style_count = 0;
    std::vector<ShipBreakdown> breakdowns;
};

ShipComputed compute_shipment(const ShipmentReport& rep) {
    ShipComputed res;
    std::unordered_map<std::string, ShipSummary> g_month, g_company, g_buyer, g_item, g_mode, g_status, g_style;
    std::unordered_set<std::string> orders, styles;
    const char* mnames[] = {"Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"};

    for (const auto& l : rep.lines) {
        res.overall.add(l);
        orders.insert(l.order);
        styles.insert(l.style);
        std::string month = "Unknown";
        if (l.ex.month >= 1 && l.ex.month <= 12) {
            char buf[32];
            std::snprintf(buf, sizeof(buf), "%04d-%02d %s", l.ex.year, l.ex.month, mnames[l.ex.month - 1]);
            month = buf;
        }
        g_month[month].add(l);
        g_company[l.company].add(l);
        g_buyer[l.buyer].add(l);
        g_item[l.item].add(l);
        g_mode[l.mode].add(l);
        g_status[l.status].add(l);
        g_style[l.style].add(l);
    }
    res.order_count = orders.size();
    res.style_count = styles.size();

    auto make_bd = [](const std::string& title, const std::string& sname,
                      const std::unordered_map<std::string, ShipSummary>& mp,
                      bool by_value, size_t limit, bool sort_alpha = false) {
        ShipBreakdown bd;
        bd.title = title;
        bd.sheet_name = sname;
        bd.has_total = (limit == 0);
        for (const auto& kv : mp) bd.entries.push_back(kv);
        if (by_value) {
            std::sort(bd.entries.begin(), bd.entries.end(),
                      [](const auto& a, const auto& b) { return a.second.value > b.second.value; });
        } else if (sort_alpha) {
            std::sort(bd.entries.begin(), bd.entries.end(),
                      [](const auto& a, const auto& b) { return a.first < b.first; });
        }
        if (limit > 0 && bd.entries.size() > limit) bd.entries.resize(limit);
        return bd;
    };

    res.breakdowns.push_back(make_bd("Monthly performance", "Monthly", g_month, false, 0, true));
    res.breakdowns.push_back(make_bd("Company", "Company", g_company, true, 0));
    res.breakdowns.push_back(make_bd("Buyer", "Buyer", g_buyer, true, 0));
    res.breakdowns.push_back(make_bd("Item", "Item", g_item, true, 0));
    res.breakdowns.push_back(make_bd("Shipping mode", "Shipping Mode", g_mode, true, 0));
    res.breakdowns.push_back(make_bd("Delivery status", "Delivery Status", g_status, true, 0));
    res.breakdowns.push_back(make_bd("Top 15 styles by value", "Top 15 Styles", g_style, true, 15));
    return res;
}

} // namespace

ShipmentReport ShipmentReport::load(const std::wstring& path) {
    auto wb = xlsx::WorkbookReader::load(path);
    const auto& grid = wb.sheet(0).rows;
    if (grid.empty()) throw std::runtime_error("Sheet is empty.");

    std::unordered_map<std::string, size_t> headers;
    for (size_t i = 0; i < grid[0].size(); ++i) headers[grid[0][i].as_string()] = i;

    auto col = [&](const std::string& name) -> size_t {
        auto it = headers.find(name);
        if (it == headers.end()) throw std::runtime_error("Missing column: " + name);
        return it->second;
    };

    size_t c_sl = col("SL"), c_comp = col("Company"), c_buyer = col("Buyer Name"),
           c_order = col("Order NO"), c_style = col("Style Ref. no."), c_item = col("Item Name"),
           c_smv = col("Item SMV"), c_plan = col("Shipment Date"), c_ex = col("Ex-Fac. Date"),
           c_mode = col("Shipping Mode"), c_qty = col("Current Ex-Fact. Qty (pcs)"),
           c_val = col("Current Ex-Fact. Value"), c_ctn = col("Current Carton Qty"),
           c_tot = col("Total Ex-Fact. Qty."), c_cm = col("Sales CM"), c_stat = col("Ex-Fact Status");

    ShipmentReport rep;
    bool text_dates = false, all_swappable = true;

    for (size_t r = 1; r < grid.size(); ++r) {
        const auto& row = grid[r];
        if (cell_num_loose(row, c_sl) <= 0.0) continue;
        double qty = cell_num_loose(row, c_qty);
        double total = cell_num_loose(row, c_tot);
        ShipLine line;
        line.company = cell_text(row, c_comp);
        line.buyer = cell_text(row, c_buyer);
        line.order = cell_text(row, c_order);
        line.style = cell_text(row, c_style);
        line.item = cell_text(row, c_item);
        line.mode = cell_text(row, c_mode);
        line.status = cell_text(row, c_stat);
        line.ex = c_ex < row.size() ? parse_ship_date(row[c_ex]) : ShipDate{};
        line.plan = c_plan < row.size() ? parse_ship_date(row[c_plan]) : ShipDate{};
        line.qty = qty;
        line.value = cell_num_loose(row, c_val);
        line.carton = cell_num_loose(row, c_ctn);
        line.minutes = cell_num_loose(row, c_smv) * qty;
        line.cm = total > 0.0 ? (cell_num_loose(row, c_cm) * qty / total) : 0.0;

        for (const auto& d : {line.ex, line.plan}) {
            if (!d.numeric) text_dates = true;
            else if (d.day > 12) all_swappable = false;
        }
        rep.lines.push_back(std::move(line));
    }

    if (text_dates && all_swappable) {
        for (auto& l : rep.lines) {
            if (l.ex.numeric) { std::swap(l.ex.day, l.ex.month); ++rep.swapped; }
            if (l.plan.numeric) { std::swap(l.plan.day, l.plan.month); ++rep.swapped; }
        }
    }
    return rep;
}

PreviewData ShipmentReport::build_preview() const {
    auto comp = compute_shipment(*this);
    PreviewData pd;

    double avg_price = comp.overall.qty > 0 ? (comp.overall.value / comp.overall.qty) : 0.0;
    double on_time = comp.overall.lines > 0 ? (100.0 * comp.overall.on_time / comp.overall.lines) : 0.0;
    pd.kpis = {
        {"Ex-Factory Qty", fmt_num(comp.overall.qty)},
        {"Ex-Factory Value", fmt_num(comp.overall.value, 2)},
        {"Cartons", fmt_num(comp.overall.carton)},
        {"Sales Minutes", fmt_num(comp.overall.minutes)},
        {"Sales CM", fmt_num(comp.overall.cm, 2)},
        {"Avg. Unit Price", fmt_num(avg_price, 2)},
        {"Orders / Styles", fmt_num(comp.order_count) + " / " + fmt_num(comp.style_count)},
        {"On-time Lines", fmt_num(on_time, 1) + "%"},
    };

    const std::vector<std::string> hdrs = {
        "Name", "Lines", "Ex-Fact Qty", "Value", "Share", "Cartons", "Sales Minutes", "Sales CM", "On-time"
    };
    auto make_row = [&](const std::string& name, const ShipSummary& s, const std::string& kind) -> PreviewRow {
        double share = comp.overall.value > 0 ? (100.0 * s.value / comp.overall.value) : 0.0;
        double ot = s.lines > 0 ? (100.0 * s.on_time / s.lines) : 0.0;
        return {{
            name, fmt_num(s.lines), fmt_num(s.qty), fmt_num(s.value, 2),
            fmt_num(share, 1) + "%", fmt_num(s.carton), fmt_num(s.minutes),
            fmt_num(s.cm, 2), fmt_num(ot, 1) + "%"
        }, kind};
    };

    for (const auto& bd : comp.breakdowns) {
        PreviewTable pt;
        pt.name = bd.title;
        pt.headers = hdrs;
        for (const auto& kv : bd.entries) pt.rows.push_back(make_row(kv.first, kv.second, ""));
        if (bd.has_total) pt.rows.push_back(make_row("Total", comp.overall, "total"));
        pd.tables.push_back(std::move(pt));
    }

    pd.status_text = "Loaded " + std::to_string(lines.size()) + " shipment lines";
    pd.meta_text = "Dates fixed: " + std::to_string(swapped);
    pd.default_output_name = "shipment_report.xlsx";
    return pd;
}

void ShipmentReport::export_xlsx(const std::wstring& path) const {
    auto comp = compute_shipment(*this);
    xlsx::WorkbookWriter wb;

    // Sheet 1: Summary KPIs
    auto& sum_ws = wb.add_sheet("Summary");
    xlsx::Style t_st;
    t_st.font_name = "Arial"; t_st.font_size = 14; t_st.bold = true; t_st.font_color = "000080";
    sum_ws.set_string(1, 1, "Southern Garments Ltd - Shipment Report 2026 (by Ex-Factory date)", t_st);

    xlsx::Style h_st;
    h_st.font_name = "Arial"; h_st.bold = true; h_st.font_color = "FFFFFF";
    h_st.fill_color = "000080"; h_st.border_thin = true; h_st.border_color = "808080";

    xlsx::Style b_st;
    b_st.font_name = "Arial"; b_st.border_thin = true; b_st.border_color = "808080";
    xlsx::Style n_int = b_st; n_int.num_fmt = "#,##0";
    xlsx::Style n_dec = b_st; n_dec.num_fmt = "#,##0.00";
    xlsx::Style n_pct = b_st; n_pct.num_fmt = "0.0%";

    sum_ws.set_string(3, 1, "Metric", h_st);
    sum_ws.set_string(3, 2, "Value", h_st);
    double avg_price = comp.overall.qty > 0 ? (comp.overall.value / comp.overall.qty) : 0.0;
    double on_time = comp.overall.lines > 0 ? (static_cast<double>(comp.overall.on_time) / comp.overall.lines) : 0.0;

    sum_ws.set_string(4, 1, "Ex-Factory Qty", b_st);      sum_ws.set_number(4, 2, comp.overall.qty, n_int);
    sum_ws.set_string(5, 1, "Ex-Factory Value", b_st);    sum_ws.set_number(5, 2, comp.overall.value, n_dec);
    sum_ws.set_string(6, 1, "Cartons", b_st);             sum_ws.set_number(6, 2, comp.overall.carton, n_int);
    sum_ws.set_string(7, 1, "Sales Minutes", b_st);       sum_ws.set_number(7, 2, comp.overall.minutes, n_int);
    sum_ws.set_string(8, 1, "Sales CM", b_st);            sum_ws.set_number(8, 2, comp.overall.cm, n_dec);
    sum_ws.set_string(9, 1, "Avg. unit price", b_st);     sum_ws.set_number(9, 2, avg_price, n_dec);
    sum_ws.set_string(10, 1, "Orders / Styles", b_st);    sum_ws.set_string(10, 2, fmt_num(comp.order_count) + " / " + fmt_num(comp.style_count), b_st);
    sum_ws.set_string(11, 1, "On-time lines", b_st);      sum_ws.set_number(11, 2, on_time, n_pct);

    xlsx::Style note_st;
    note_st.font_name = "Arial"; note_st.italic = true; note_st.font_size = 9;
    sum_ws.set_string(13, 1, "Dates with day and month corrected: " + std::to_string(swapped), note_st);
    sum_ws.set_col_width(1, 26);
    sum_ws.set_col_width(2, 22);
    sum_ws.set_fit_to_page(1, 0);

    // Breakdown sheets
    const std::vector<std::string> hdrs = {
        "Name", "Lines", "Ex-Fact Qty", "Value", "Share", "Cartons", "Sales Minutes", "Sales CM", "On-time"
    };
    for (const auto& bd : comp.breakdowns) {
        auto& ws = wb.add_sheet(bd.sheet_name);
        ws.set_string(1, 1, bd.title, t_st);
        for (size_t c = 0; c < hdrs.size(); ++c) ws.set_string(3, static_cast<int>(c + 1), hdrs[c], h_st);

        auto write_row = [&](int r, const std::string& name, const ShipSummary& s, bool is_total) {
            xlsx::Style sb = b_st, si = n_int, sd = n_dec, sp = n_pct;
            if (is_total) {
                for (auto* p : {&sb, &si, &sd, &sp}) { p->bold = true; p->fill_color = "D4D0C8"; }
            }
            double share = comp.overall.value > 0 ? (s.value / comp.overall.value) : 0.0;
            double ot = s.lines > 0 ? (static_cast<double>(s.on_time) / s.lines) : 0.0;
            ws.set_string(r, 1, name, sb);
            ws.set_number(r, 2, s.lines, si);
            ws.set_number(r, 3, s.qty, si);
            ws.set_number(r, 4, s.value, sd);
            ws.set_number(r, 5, share, sp);
            ws.set_number(r, 6, s.carton, si);
            ws.set_number(r, 7, s.minutes, si);
            ws.set_number(r, 8, s.cm, sd);
            ws.set_number(r, 9, ot, sp);
        };

        int row = 4;
        for (const auto& kv : bd.entries) write_row(row++, kv.first, kv.second, false);
        if (bd.has_total) write_row(row++, "Total", comp.overall, true);

        ws.set_col_width(1, 28);
        for (int c = 2; c <= 9; ++c) ws.set_col_width(c, 15);
        ws.freeze_panes(4, 1);
        ws.set_landscape(true);
        ws.set_fit_to_page(1, 0);
    }
    wb.save(path);
}

} // namespace sgl
