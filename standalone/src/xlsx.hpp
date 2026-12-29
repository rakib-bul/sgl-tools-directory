#pragma once

#include <cstdint>
#include <deque>
#include <map>
#include <string>
#include <utility>
#include <vector>

namespace xlsx {

struct CellValue {
    enum class Kind { Empty, String, Number, Bool };
    Kind kind = Kind::Empty;
    std::string text;
    double number = 0.0;
    bool is_date = false;

    bool is_empty() const { return kind == Kind::Empty || (kind == Kind::String && text.empty()); }
    bool is_number() const { return kind == Kind::Number; }
    std::string as_string() const;
    double as_number() const { return kind == Kind::Number ? number : 0.0; }
};

using Grid = std::vector<std::vector<CellValue>>;

struct SheetData {
    std::string name;
    Grid rows;
};

class WorkbookReader {
public:
    static WorkbookReader load(const std::wstring& path);
    const std::vector<std::string>& sheet_names() const { return names_; }
    const SheetData& sheet(size_t index = 0) const;
    const SheetData& sheet_by_name(const std::string& name) const;

private:
    std::vector<std::string> names_;
    std::vector<SheetData> sheets_;
};

// --- Writer ---

struct Style {
    std::string font_name = "Arial";
    double font_size = 10.0;
    bool bold = false;
    bool italic = false;
    std::string font_color = "000000";   // 6-hex RRGGBB
    std::string fill_color;              // empty = none, else 6-hex RRGGBB
    bool border_thin = false;
    std::string border_color = "000000";
    std::string h_align;                 // "", "left", "center", "right"
    std::string v_align;                 // "", "center", "top", "bottom"
    bool wrap_text = false;
    std::string num_fmt;                 // e.g. "#,##0", "0.00%", "dd/mm/yyyy"

    bool operator==(const Style& o) const;
};

struct WriteCell {
    enum class Kind { Empty, String, Number, Formula };
    Kind kind = Kind::Empty;
    std::string text;
    double number = 0.0;
    Style style;
};

struct MergeRange {
    int r1 = 1, c1 = 1, r2 = 1, c2 = 1; // 1-based
};

class WriteSheet {
public:
    explicit WriteSheet(std::string name) : name_(std::move(name)) {}

    const std::string& name() const { return name_; }
    void set_cell(int row, int col, const WriteCell& cell);
    void set_string(int row, int col, const std::string& val, const Style& st = {});
    void set_number(int row, int col, double val, const Style& st = {});
    void set_formula(int row, int col, const std::string& formula_no_eq, const Style& st = {});
    void set_style(int row, int col, const Style& st);
    void set_col_width(int col, double width);
    void merge_cells(int r1, int c1, int r2, int c2);
    void freeze_panes(int row, int col); // 1-based top-left scrollable cell (e.g. 2,1 = A2; 5,3 = C5)
    void set_auto_filter(const std::string& ref);
    void set_landscape(bool landscape = true);
    void set_fit_to_page(int width = 1, int height = 0);
    void set_print_title_rows(const std::string& rows_ref); // e.g. "4:4"

    int max_row() const { return max_row_; }
    int max_col() const { return max_col_; }
    const std::map<std::pair<int, int>, WriteCell>& cells() const { return cells_; }
    const std::map<int, double>& col_widths() const { return col_widths_; }
    const std::vector<MergeRange>& merges() const { return merges_; }
    int freeze_row() const { return freeze_row_; }
    int freeze_col() const { return freeze_col_; }
    const std::string& auto_filter() const { return auto_filter_; }
    bool landscape() const { return landscape_; }
    bool fit_to_page() const { return fit_to_page_; }
    int fit_width() const { return fit_width_; }
    int fit_height() const { return fit_height_; }
    const std::string& print_title_rows() const { return print_title_rows_; }

private:
    std::string name_;
    std::map<std::pair<int, int>, WriteCell> cells_;
    std::map<int, double> col_widths_;
    std::vector<MergeRange> merges_;
    int max_row_ = 0;
    int max_col_ = 0;
    int freeze_row_ = 0;
    int freeze_col_ = 0;
    std::string auto_filter_;
    bool landscape_ = false;
    bool fit_to_page_ = false;
    int fit_width_ = 1;
    int fit_height_ = 0;
    std::string print_title_rows_;
};

class WorkbookWriter {
public:
    WriteSheet& add_sheet(const std::string& name);
    void save(const std::wstring& path) const;

private:
    std::deque<WriteSheet> sheets_;
};

// Helpers
std::string col_letter(int col_1based);
int col_index_from_ref(const std::string& ref); // 0-based
std::string format_excel_serial_dmy(double serial);
std::string xml_escape(const std::string& s);

} // namespace xlsx
