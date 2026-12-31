#include "module_registry.hpp"

#include <stdexcept>

namespace sgl {

const std::vector<ModuleDescriptor>& module_registry() {
    static const std::vector<ModuleDescriptor> modules = {
        {ToolKind::PoWise, L"1. PO Wise Report", L"1. PO Wise Production", L"PO Wise Production Report (Sewing 95)", L" Columns "},
        {ToolKind::Dhu, L"2. DHU Report", L"2. DHU Report Maker", L"DHU Report Maker 95 (Sewing & Finishing)", L" Report Mode "},
        {ToolKind::Store, L"3. Store Report", L"3. Store Report", L"Store Return & Replace Report", L" Workbook Sheet "},
        {ToolKind::Shipment, L"4. Shipment Report", L"4. Shipment Report", L"Shipment Report 2026 (Ex-Factory)", L" Shipment Summary KPIs "},
    };
    return modules;
}

const ModuleDescriptor* module_for(ToolKind kind) {
    for (const auto& module : module_registry()) {
        if (module.kind == kind) return &module;
    }
    return nullptr;
}

bool ReportSession::load(ToolKind kind, const std::wstring& path, DhuMode dhu_mode,
                         const std::string& store_sheet,
                         const std::vector<std::string>& po_columns) {
    report_kind_ = kind;
    switch (kind) {
        case ToolKind::PoWise:
            po_ = PoReport::load(path);
            preview_ = po_->build_preview(po_columns);
            return true;
        case ToolKind::Dhu:
            dhu_ = DhuReport::load(path, dhu_mode);
            preview_ = dhu_->build_preview();
            return true;
        case ToolKind::Store:
            store_ = StoreReport::load(path, store_sheet);
            preview_ = store_->build_preview();
            return true;
        case ToolKind::Shipment:
            shipment_ = ShipmentReport::load(path);
            preview_ = shipment_->build_preview();
            return true;
    }
    return false;
}

void ReportSession::export_xlsx(const std::wstring& path,
                                const std::vector<std::string>& po_columns) const {
    if (!report_kind_) throw std::runtime_error("No report is loaded.");
    switch (*report_kind_) {
        case ToolKind::PoWise: po_->export_xlsx(path, po_columns); return;
        case ToolKind::Dhu: dhu_->export_xlsx(path); return;
        case ToolKind::Store: store_->export_xlsx(path); return;
        case ToolKind::Shipment: shipment_->export_xlsx(path); return;
    }
}

void ReportSession::rebuild_preview(const std::vector<std::string>& po_columns) {
    if (report_kind_ && *report_kind_ == ToolKind::PoWise && po_) {
        preview_ = po_->build_preview(po_columns);
    }
}

const std::string& ReportSession::store_sheet() const {
    static const std::string empty;
    return store_ ? store_->sheet_name : empty;
}

} // namespace sgl
