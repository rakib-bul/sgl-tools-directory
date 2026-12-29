#pragma once

#include "xlsx.hpp"

#include <map>
#include <string>
#include <utility>
#include <vector>

namespace sgl {

enum class ToolKind {
    PoWise = 0,
    Dhu = 1,
    Store = 2,
    Shipment = 3,
};

enum class DhuMode {
    Sewing = 0,
    Finishing = 1,
};

struct PreviewRow {
    std::vector<std::string> cells;
    std::string kind; // "", "line", "floor", "grand", "total"
};

struct PreviewTable {
    std::string name;
    std::vector<std::string> headers;
    std::vector<PreviewRow> rows;
};

struct PreviewData {
    std::vector<PreviewTable> tables;
    std::vector<std::pair<std::string, std::string>> kpis;
    std::vector<std::string> sheet_names;
    std::string status_text;
    std::string meta_text;
    std::string default_output_name;
};

// --- 1. PO Wise Production Report ---
struct PoRow {
    std::map<std::string, std::string> text;
    std::map<std::string, double> nums;
    std::string line;
    int floor = 0;
};

struct PoReport {
    std::vector<PoRow> rows;
    std::string date;

    static PoReport load(const std::wstring& path);
    static const std::vector<std::string>& all_columns();
    PreviewData build_preview(const std::vector<std::string>& selected_cols) const;
    void export_xlsx(const std::wstring& path, const std::vector<std::string>& selected_cols) const;
};

// --- 2. DHU Report Maker ---
struct DhuSewingRow {
    std::string line, buyer, style;
    double checked = 0, good = 0, alter = 0, reject = 0, rectified = 0, defects = 0;
};

struct DhuFinishingRow {
    std::string sl, buyer, style;
    double checked = 0, good = 0, reject = 0, alter = 0, spot = 0;
    double alter_replace = 0, reject_replace = 0, reject_balance = 0, alter_balance = 0, defects = 0;
};

struct DhuReport {
    DhuMode mode = DhuMode::Sewing;
    std::string period;
    std::vector<DhuSewingRow> sewing_rows;
    std::map<std::string, double> defect_totals;
    std::vector<DhuFinishingRow> finishing_rows;

    static DhuReport load(const std::wstring& path, DhuMode mode);
    PreviewData build_preview() const;
    void export_xlsx(const std::wstring& path) const;
};

// --- 3. Store Report ---
struct StoreTable {
    std::string section;
    std::string sub;
    std::vector<std::string> header;
    int header_row = 0;
    std::vector<std::vector<xlsx::CellValue>> rows;
    bool has_total = false;
    std::vector<xlsx::CellValue> total_row;

    std::string label() const {
        return sub == "Order Item" ? section : (section + " / " + sub);
    }
};

struct StoreReport {
    std::string title;
    std::string company;
    std::string sheet_name;
    std::string sheet_date;
    std::vector<std::string> sheet_names;
    std::vector<StoreTable> tables;

    static StoreReport load(const std::wstring& path, const std::string& sheet_name = "");
    PreviewData build_preview() const;
    void export_xlsx(const std::wstring& path) const;
};

// --- 4. Shipment Report ---
struct ShipDate {
    int year = 0, month = 0, day = 0;
    bool numeric = false;
    int key() const { return year * 10000 + month * 100 + day; }
};

struct ShipLine {
    std::string company, buyer, order, style, item, mode, status;
    ShipDate ex, plan;
    double qty = 0, value = 0, carton = 0, minutes = 0, cm = 0;
};

struct ShipSummary {
    double qty = 0, value = 0, carton = 0, minutes = 0, cm = 0;
    int lines = 0, on_time = 0;
    void add(const ShipLine& l) {
        qty += l.qty;
        value += l.value;
        carton += l.carton;
        minutes += l.minutes;
        cm += l.cm;
        lines += 1;
        on_time += (l.ex.key() <= l.plan.key()) ? 1 : 0;
    }
};

struct ShipmentReport {
    std::vector<ShipLine> lines;
    int swapped = 0;

    static ShipmentReport load(const std::wstring& path);
    PreviewData build_preview() const;
    void export_xlsx(const std::wstring& path) const;
};

} // namespace sgl
