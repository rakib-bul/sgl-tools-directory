#pragma once

#include "engines.hpp"

#include <cstddef>
#include <optional>
#include <string>
#include <vector>

namespace sgl {

// UI metadata is kept separate from report implementations. Adding a module
// starts with one descriptor here; the report-specific code remains behind the
// ReportSession boundary.
struct ModuleDescriptor {
    ToolKind kind;
    const wchar_t* button_text;
    const wchar_t* menu_text;
    const wchar_t* title;
    const wchar_t* option_title;
};

const std::vector<ModuleDescriptor>& module_registry();
const ModuleDescriptor* module_for(ToolKind kind);

class ReportSession {
public:
    bool load(ToolKind kind, const std::wstring& path, DhuMode dhu_mode,
              const std::string& store_sheet,
              const std::vector<std::string>& po_columns);
    void export_xlsx(const std::wstring& path,
                     const std::vector<std::string>& po_columns) const;
    void rebuild_preview(const std::vector<std::string>& po_columns);
    const std::string& store_sheet() const;

    const PreviewData& preview() const { return preview_; }
    bool has_report() const { return report_kind_.has_value(); }
    ToolKind kind() const { return *report_kind_; }

private:
    std::optional<ToolKind> report_kind_;
    std::optional<PoReport> po_;
    std::optional<DhuReport> dhu_;
    std::optional<StoreReport> store_;
    std::optional<ShipmentReport> shipment_;
    PreviewData preview_;
};

} // namespace sgl
