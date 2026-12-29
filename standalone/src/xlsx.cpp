#include "xlsx.hpp"

#include <algorithm>
#include <cctype>
#include <cstdio>
#include <cstring>
#include <ctime>
#include <iomanip>
#include <sstream>
#include <stdexcept>
#include <unordered_map>
#include <unordered_set>
#include <zlib.h>

namespace xlsx {

namespace {

uint16_t read_u16(const uint8_t* p) {
    return static_cast<uint16_t>(p[0]) | (static_cast<uint16_t>(p[1]) << 8);
}

uint32_t read_u32(const uint8_t* p) {
    return static_cast<uint32_t>(p[0]) |
           (static_cast<uint32_t>(p[1]) << 8) |
           (static_cast<uint32_t>(p[2]) << 16) |
           (static_cast<uint32_t>(p[3]) << 24);
}

void write_u16(std::string& out, uint16_t v) {
    out.push_back(static_cast<char>(v & 0xFF));
    out.push_back(static_cast<char>((v >> 8) & 0xFF));
}

void write_u32(std::string& out, uint32_t v) {
    out.push_back(static_cast<char>(v & 0xFF));
    out.push_back(static_cast<char>((v >> 8) & 0xFF));
    out.push_back(static_cast<char>((v >> 16) & 0xFF));
    out.push_back(static_cast<char>((v >> 24) & 0xFF));
}

std::string read_file_bytes(const std::wstring& path) {
    FILE* f = _wfopen(path.c_str(), L"rb");
    if (!f) throw std::runtime_error("Cannot open file for reading.");
    std::fseek(f, 0, SEEK_END);
    long sz = std::ftell(f);
    if (sz < 0) {
        std::fclose(f);
        throw std::runtime_error("Cannot determine file size.");
    }
    std::fseek(f, 0, SEEK_SET);
    std::string data(static_cast<size_t>(sz), '\0');
    if (sz > 0 && std::fread(&data[0], 1, static_cast<size_t>(sz), f) != static_cast<size_t>(sz)) {
        std::fclose(f);
        throw std::runtime_error("Failed to read file.");
    }
    std::fclose(f);
    return data;
}

void write_file_bytes(const std::wstring& path, const std::string& data) {
    FILE* f = _wfopen(path.c_str(), L"wb");
    if (!f) throw std::runtime_error("Cannot open file for writing.");
    if (!data.empty() && std::fwrite(data.data(), 1, data.size(), f) != data.size()) {
        std::fclose(f);
        throw std::runtime_error("Failed to write output file.");
    }
    std::fclose(f);
}

struct ZipEntry {
    uint16_t method = 0;
    uint32_t comp_size = 0;
    uint32_t uncomp_size = 0;
    uint32_t local_offset = 0;
};

class ZipReader {
public:
    explicit ZipReader(std::string bytes) : data_(std::move(bytes)) {
        parse_central_dir();
    }

    bool has(const std::string& name) const {
        return entries_.find(name) != entries_.end();
    }

    std::vector<std::string> names() const {
        std::vector<std::string> out;
        out.reserve(entries_.size());
        for (const auto& kv : entries_) out.push_back(kv.first);
        return out;
    }

    std::string read(const std::string& name) const {
        auto it = entries_.find(name);
        if (it == entries_.end()) throw std::runtime_error("Missing ZIP entry: " + name);
        const ZipEntry& e = it->second;
        const size_t n = data_.size();
        if (e.local_offset + 30 > n) throw std::runtime_error("Corrupt ZIP local header.");
        const uint8_t* lh = reinterpret_cast<const uint8_t*>(data_.data()) + e.local_offset;
        if (read_u32(lh) != 0x04034B50) throw std::runtime_error("Invalid ZIP local header signature.");
        uint16_t fn_len = read_u16(lh + 26);
        uint16_t ex_len = read_u16(lh + 28);
        size_t data_off = static_cast<size_t>(e.local_offset) + 30 + fn_len + ex_len;
        if (data_off + e.comp_size > n) throw std::runtime_error("Corrupt ZIP entry data.");
        const char* src = data_.data() + data_off;

        if (e.method == 0) {
            return std::string(src, e.comp_size);
        }
        if (e.method != 8) {
            throw std::runtime_error("Unsupported ZIP compression method.");
        }

        z_stream zs{};
        if (inflateInit2(&zs, -MAX_WBITS) != Z_OK) {
            throw std::runtime_error("zlib inflateInit2 failed.");
        }
        zs.next_in = reinterpret_cast<Bytef*>(const_cast<char*>(src));
        zs.avail_in = static_cast<uInt>(e.comp_size);

        std::string out;
        out.resize(e.uncomp_size > 0 ? e.uncomp_size : 4096);
        size_t total = 0;
        int ret = Z_OK;
        while (true) {
            if (total == out.size()) out.resize(out.size() * 2 + 4096);
            zs.next_out = reinterpret_cast<Bytef*>(&out[total]);
            zs.avail_out = static_cast<uInt>(out.size() - total);
            ret = inflate(&zs, Z_NO_FLUSH);
            total = zs.total_out;
            if (ret == Z_STREAM_END) break;
            if (ret != Z_OK) {
                inflateEnd(&zs);
                throw std::runtime_error("zlib inflate failed.");
            }
        }
        inflateEnd(&zs);
        out.resize(total);
        return out;
    }

private:
    std::string data_;
    std::unordered_map<std::string, ZipEntry> entries_;

    void parse_central_dir() {
        const size_t n = data_.size();
        if (n < 22) throw std::runtime_error("Not a valid XLSX/ZIP file.");
        const uint8_t* p = reinterpret_cast<const uint8_t*>(data_.data());
        size_t min_pos = n > 65557 ? n - 65557 : 0;
        size_t eocd = std::string::npos;
        for (size_t i = n - 22;; --i) {
            if (read_u32(p + i) == 0x06054B50) {
                uint16_t comment_len = read_u16(p + i + 20);
                if (i + 22 + comment_len == n) {
                    eocd = i;
                    break;
                }
            }
            if (i == min_pos) break;
        }
        if (eocd == std::string::npos) throw std::runtime_error("ZIP end-of-central-directory not found.");

        uint16_t total_entries = read_u16(p + eocd + 10);
        uint32_t cd_offset = read_u32(p + eocd + 16);
        size_t pos = cd_offset;
        for (uint16_t idx = 0; idx < total_entries; ++idx) {
            if (pos + 46 > n || read_u32(p + pos) != 0x02014B50) {
                throw std::runtime_error("Corrupt ZIP central directory.");
            }
            ZipEntry e;
            e.method = read_u16(p + pos + 10);
            e.comp_size = read_u32(p + pos + 20);
            e.uncomp_size = read_u32(p + pos + 24);
            uint16_t fn_len = read_u16(p + pos + 28);
            uint16_t ex_len = read_u16(p + pos + 30);
            uint16_t cm_len = read_u16(p + pos + 32);
            e.local_offset = read_u32(p + pos + 42);
            if (pos + 46 + fn_len + ex_len + cm_len > n) {
                throw std::runtime_error("Corrupt ZIP central directory entry.");
            }
            std::string name(reinterpret_cast<const char*>(p + pos + 46), fn_len);
            entries_[name] = e;
            pos += 46 + fn_len + ex_len + cm_len;
        }
    }
};

std::string deflate_raw(const std::string& input) {
    z_stream zs{};
    if (deflateInit2(&zs, Z_DEFAULT_COMPRESSION, Z_DEFLATED, -MAX_WBITS, 8, Z_DEFAULT_STRATEGY) != Z_OK) {
        throw std::runtime_error("zlib deflateInit2 failed.");
    }
    zs.next_in = reinterpret_cast<Bytef*>(const_cast<char*>(input.data()));
    zs.avail_in = static_cast<uInt>(input.size());

    std::string out(deflateBound(&zs, static_cast<uLong>(input.size())) + 64, '\0');
    zs.next_out = reinterpret_cast<Bytef*>(&out[0]);
    zs.avail_out = static_cast<uInt>(out.size());
    int ret = deflate(&zs, Z_FINISH);
    if (ret != Z_STREAM_END) {
        deflateEnd(&zs);
        throw std::runtime_error("zlib deflate failed.");
    }
    out.resize(zs.total_out);
    deflateEnd(&zs);
    return out;
}

class ZipWriter {
public:
    void add(const std::string& name, const std::string& content) {
        items_.push_back({name, content});
    }

    std::string build() const {
        std::string out;
        struct Rec {
            std::string name;
            uint32_t crc;
            uint32_t comp_size;
            uint32_t uncomp_size;
            uint32_t offset;
        };
        std::vector<Rec> recs;
        recs.reserve(items_.size());

        for (const auto& kv : items_) {
            const std::string& name = kv.first;
            const std::string& raw = kv.second;
            uint32_t crc = static_cast<uint32_t>(crc32(0L, reinterpret_cast<const Bytef*>(raw.data()),
                                                          static_cast<uInt>(raw.size())));
            std::string comp = deflate_raw(raw);
            uint32_t offset = static_cast<uint32_t>(out.size());

            write_u32(out, 0x04034B50);
            write_u16(out, 20);
            write_u16(out, 0x0800); // UTF-8
            write_u16(out, 8);      // deflate
            write_u16(out, 0);      // time
            write_u16(out, 0x5421); // date
            write_u32(out, crc);
            write_u32(out, static_cast<uint32_t>(comp.size()));
            write_u32(out, static_cast<uint32_t>(raw.size()));
            write_u16(out, static_cast<uint16_t>(name.size()));
            write_u16(out, 0);
            out.append(name);
            out.append(comp);

            recs.push_back({name, crc, static_cast<uint32_t>(comp.size()),
                            static_cast<uint32_t>(raw.size()), offset});
        }

        uint32_t cd_offset = static_cast<uint32_t>(out.size());
        for (const auto& r : recs) {
            write_u32(out, 0x02014B50);
            write_u16(out, 20);
            write_u16(out, 20);
            write_u16(out, 0x0800);
            write_u16(out, 8);
            write_u16(out, 0);
            write_u16(out, 0x5421);
            write_u32(out, r.crc);
            write_u32(out, r.comp_size);
            write_u32(out, r.uncomp_size);
            write_u16(out, static_cast<uint16_t>(r.name.size()));
            write_u16(out, 0);
            write_u16(out, 0);
            write_u16(out, 0);
            write_u16(out, 0);
            write_u32(out, 0);
            write_u32(out, r.offset);
            out.append(r.name);
        }
        uint32_t cd_size = static_cast<uint32_t>(out.size()) - cd_offset;

        write_u32(out, 0x06054B50);
        write_u16(out, 0);
        write_u16(out, 0);
        write_u16(out, static_cast<uint16_t>(recs.size()));
        write_u16(out, static_cast<uint16_t>(recs.size()));
        write_u32(out, cd_size);
        write_u32(out, cd_offset);
        write_u16(out, 0);
        return out;
    }

private:
    std::vector<std::pair<std::string, std::string>> items_;
};

// --- Minimal XML DOM for XLSX reading ---

std::string xml_unescape(const std::string& s) {
    std::string out;
    out.reserve(s.size());
    for (size_t i = 0; i < s.size(); ++i) {
        if (s[i] == '&') {
            size_t semi = s.find(';', i + 1);
            if (semi != std::string::npos && semi - i <= 10) {
                std::string ent = s.substr(i + 1, semi - i - 1);
                if (ent == "amp") { out.push_back('&'); i = semi; continue; }
                if (ent == "lt") { out.push_back('<'); i = semi; continue; }
                if (ent == "gt") { out.push_back('>'); i = semi; continue; }
                if (ent == "quot") { out.push_back('"'); i = semi; continue; }
                if (ent == "apos") { out.push_back('\''); i = semi; continue; }
                if (!ent.empty() && ent[0] == '#') {
                    unsigned long cp = 0;
                    if (ent.size() > 1 && (ent[1] == 'x' || ent[1] == 'X')) {
                        cp = std::strtoul(ent.c_str() + 2, nullptr, 16);
                    } else {
                        cp = std::strtoul(ent.c_str() + 1, nullptr, 10);
                    }
                    if (cp < 0x80) {
                        out.push_back(static_cast<char>(cp));
                    } else if (cp < 0x800) {
                        out.push_back(static_cast<char>(0xC0 | (cp >> 6)));
                        out.push_back(static_cast<char>(0x80 | (cp & 0x3F)));
                    } else if (cp < 0x10000) {
                        out.push_back(static_cast<char>(0xE0 | (cp >> 12)));
                        out.push_back(static_cast<char>(0x80 | ((cp >> 6) & 0x3F)));
                        out.push_back(static_cast<char>(0x80 | (cp & 0x3F)));
                    }
                    i = semi;
                    continue;
                }
            }
        }
        out.push_back(s[i]);
    }
    return out;
}

std::string strip_ns(const std::string& tag) {
    size_t colon = tag.find(':');
    return colon == std::string::npos ? tag : tag.substr(colon + 1);
}

struct XmlNode {
    std::string tag;
    std::unordered_map<std::string, std::string> attrs;
    std::string text;
    std::vector<XmlNode> children;

    std::string attr(const std::string& key) const {
        auto it = attrs.find(key);
        return it == attrs.end() ? std::string() : it->second;
    }

    const XmlNode* child(const std::string& name) const {
        for (const auto& c : children) {
            if (c.tag == name) return &c;
        }
        return nullptr;
    }
};

void collect_text(const XmlNode& node, std::string& out) {
    out += node.text;
    for (const auto& c : node.children) collect_text(c, out);
}

XmlNode parse_xml(const std::string& xml) {
    XmlNode root;
    root.tag = "__root__";
    std::vector<XmlNode*> stack = {&root};
    const size_t n = xml.size();
    size_t i = 0;

    while (i < n) {
        size_t lt = xml.find('<', i);
        if (lt == std::string::npos) {
            stack.back()->text += xml_unescape(xml.substr(i));
            break;
        }
        if (lt > i) {
            stack.back()->text += xml_unescape(xml.substr(i, lt - i));
        }
        if (lt + 1 >= n) break;

        if (xml[lt + 1] == '?' || xml[lt + 1] == '!') {
            if (xml.compare(lt, 9, "<![CDATA[") == 0) {
                size_t end = xml.find("]]>", lt + 9);
                if (end == std::string::npos) break;
                stack.back()->text += xml.substr(lt + 9, end - (lt + 9));
                i = end + 3;
            } else if (xml.compare(lt, 4, "<!--") == 0) {
                size_t end = xml.find("-->", lt + 4);
                i = (end == std::string::npos) ? n : end + 3;
            } else {
                size_t end = xml.find('>', lt + 2);
                i = (end == std::string::npos) ? n : end + 1;
            }
            continue;
        }

        if (xml[lt + 1] == '/') {
            size_t gt = xml.find('>', lt + 2);
            if (gt == std::string::npos) break;
            if (stack.size() > 1) stack.pop_back();
            i = gt + 1;
            continue;
        }

        // Start tag
        size_t pos = lt + 1;
        while (pos < n && !std::isspace(static_cast<unsigned char>(xml[pos])) && xml[pos] != '>' && xml[pos] != '/') {
            ++pos;
        }
        XmlNode node;
        node.tag = strip_ns(xml.substr(lt + 1, pos - (lt + 1)));

        bool self_closing = false;
        while (pos < n) {
            while (pos < n && std::isspace(static_cast<unsigned char>(xml[pos]))) ++pos;
            if (pos >= n) break;
            if (xml[pos] == '/') {
                self_closing = true;
                ++pos;
                if (pos < n && xml[pos] == '>') ++pos;
                break;
            }
            if (xml[pos] == '>') {
                ++pos;
                break;
            }
            size_t k0 = pos;
            while (pos < n && xml[pos] != '=' && !std::isspace(static_cast<unsigned char>(xml[pos])) && xml[pos] != '>') ++pos;
            std::string key = strip_ns(xml.substr(k0, pos - k0));
            while (pos < n && (std::isspace(static_cast<unsigned char>(xml[pos])) || xml[pos] == '=')) ++pos;
            std::string val;
            if (pos < n && (xml[pos] == '"' || xml[pos] == '\'')) {
                char q = xml[pos++];
                size_t v0 = pos;
                while (pos < n && xml[pos] != q) ++pos;
                val = xml_unescape(xml.substr(v0, pos - v0));
                if (pos < n && xml[pos] == q) ++pos;
            }
            if (!key.empty()) node.attrs[key] = val;
        }

        stack.back()->children.push_back(std::move(node));
        if (!self_closing) {
            stack.push_back(&stack.back()->children.back());
        }
        i = pos;
    }
    return root;
}

bool is_date_numfmt_id(int id, const std::unordered_map<int, std::string>& custom_fmts) {
    if ((id >= 14 && id <= 22) || (id >= 45 && id <= 47)) return true;
    auto it = custom_fmts.find(id);
    if (it == custom_fmts.end()) return false;
    std::string f;
    for (char c : it->second) {
        if (c == '[' || c == '"') continue;
        f.push_back(static_cast<char>(std::tolower(static_cast<unsigned char>(c))));
    }
    return f.find('y') != std::string::npos && f.find('d') != std::string::npos;
}

std::vector<bool> parse_date_styles(const ZipReader& zip) {
    std::vector<bool> xf_is_date;
    if (!zip.has("xl/styles.xml")) return xf_is_date;
    XmlNode root = parse_xml(zip.read("xl/styles.xml"));
    const XmlNode* ss = root.child("styleSheet");
    if (!ss) return xf_is_date;

    std::unordered_map<int, std::string> custom_fmts;
    if (const XmlNode* numFmts = ss->child("numFmts")) {
        for (const auto& nf : numFmts->children) {
            if (nf.tag == "numFmt") {
                int id = std::atoi(nf.attr("numFmtId").c_str());
                custom_fmts[id] = nf.attr("formatCode");
            }
        }
    }
    if (const XmlNode* xfs = ss->child("cellXfs")) {
        for (const auto& xf : xfs->children) {
            if (xf.tag == "xf") {
                int id = std::atoi(xf.attr("numFmtId").c_str());
                xf_is_date.push_back(is_date_numfmt_id(id, custom_fmts));
            }
        }
    }
    return xf_is_date;
}

} // namespace

std::string CellValue::as_string() const {
    if (kind == Kind::Empty) return "";
    if (kind == Kind::String) return text;
    if (kind == Kind::Bool) return number != 0.0 ? "TRUE" : "FALSE";
    if (!text.empty()) return text;
    std::ostringstream oss;
    oss << number;
    return oss.str();
}

std::string col_letter(int col_1based) {
    std::string res;
    int n = col_1based;
    while (n > 0) {
        int rem = (n - 1) % 26;
        res.push_back(static_cast<char>('A' + rem));
        n = (n - 1) / 26;
    }
    std::reverse(res.begin(), res.end());
    return res;
}

int col_index_from_ref(const std::string& ref) {
    int result = 0;
    bool any = false;
    for (char c : ref) {
        if (c >= 'A' && c <= 'Z') {
            result = result * 26 + (c - 'A' + 1);
            any = true;
        } else if (c >= 'a' && c <= 'z') {
            result = result * 26 + (c - 'a' + 1);
            any = true;
        } else {
            break;
        }
    }
    return any ? result - 1 : 0;
}

std::string format_excel_serial_dmy(double serial) {
    if (serial < 1.0) return "";
    std::tm tm{};
    tm.tm_year = 1899 - 1900;
    tm.tm_mon = 11;
    tm.tm_mday = 30 + static_cast<int>(serial);
    std::mktime(&tm);
    char buf[32];
    std::snprintf(buf, sizeof(buf), "%02d-%02d-%04d", tm.tm_mday, tm.tm_mon + 1, tm.tm_year + 1900);
    return buf;
}

std::string xml_escape(const std::string& s) {
    std::string out;
    out.reserve(s.size());
    for (char c : s) {
        switch (c) {
            case '&': out += "&amp;"; break;
            case '<': out += "&lt;"; break;
            case '>': out += "&gt;"; break;
            case '"': out += "&quot;"; break;
            case '\'': out += "&apos;"; break;
            default:
                if (static_cast<unsigned char>(c) >= 0x20 || c == '\t' || c == '\n' || c == '\r') {
                    out.push_back(c);
                }
                break;
        }
    }
    return out;
}

WorkbookReader WorkbookReader::load(const std::wstring& path) {
    ZipReader zip(read_file_bytes(path));
    WorkbookReader wb;

    std::vector<std::string> shared;
    if (zip.has("xl/sharedStrings.xml")) {
        XmlNode root = parse_xml(zip.read("xl/sharedStrings.xml"));
        if (const XmlNode* sst = root.child("sst")) {
            for (const auto& si : sst->children) {
                if (si.tag == "si") {
                    std::string s;
                    collect_text(si, s);
                    shared.push_back(std::move(s));
                }
            }
        }
    }

    std::vector<bool> xf_is_date = parse_date_styles(zip);

    std::unordered_map<std::string, std::string> rels;
    if (zip.has("xl/_rels/workbook.xml.rels")) {
        XmlNode root = parse_xml(zip.read("xl/_rels/workbook.xml.rels"));
        if (const XmlNode* rs = root.child("Relationships")) {
            for (const auto& r : rs->children) {
                if (r.tag == "Relationship") {
                    std::string target = r.attr("Target");
                    if (!target.empty() && target[0] == '/') target.erase(target.begin());
                    else if (target.compare(0, 3, "xl/") != 0) target = "xl/" + target;
                    rels[r.attr("Id")] = target;
                }
            }
        }
    }

    std::vector<std::pair<std::string, std::string>> sheet_defs;
    if (zip.has("xl/workbook.xml")) {
        XmlNode root = parse_xml(zip.read("xl/workbook.xml"));
        if (const XmlNode* wbn = root.child("workbook")) {
            if (const XmlNode* sheets = wbn->child("sheets")) {
                for (const auto& sh : sheets->children) {
                    if (sh.tag == "sheet") {
                        std::string name = sh.attr("name");
                        std::string rid = sh.attr("id");
                        auto it = rels.find(rid);
                        if (it != rels.end() && zip.has(it->second)) {
                            sheet_defs.push_back({name, it->second});
                        }
                    }
                }
            }
        }
    }

    if (sheet_defs.empty()) {
        for (const auto& n : zip.names()) {
            if (n.compare(0, 14, "xl/worksheets/") == 0 && n.find("_rels") == std::string::npos) {
                sheet_defs.push_back({"Sheet1", n});
                break;
            }
        }
    }
    if (sheet_defs.empty()) throw std::runtime_error("Workbook has no worksheet.");

    for (const auto& def : sheet_defs) {
        SheetData sd;
        sd.name = def.first;
        XmlNode root = parse_xml(zip.read(def.second));
        const XmlNode* ws = root.child("worksheet");
        const XmlNode* sdata = ws ? ws->child("sheetData") : nullptr;
        if (sdata) {
            for (const auto& row_node : sdata->children) {
                if (row_node.tag != "row") continue;
                int row_idx_1based = std::atoi(row_node.attr("r").c_str());
                if (row_idx_1based > 0) {
                    while (static_cast<int>(sd.rows.size()) < row_idx_1based - 1) {
                        sd.rows.emplace_back();
                    }
                }
                std::vector<CellValue> row;
                int fallback_col = 0;
                for (const auto& cnode : row_node.children) {
                    if (cnode.tag != "c") continue;
                    std::string ref = cnode.attr("r");
                    int col = ref.empty() ? fallback_col : col_index_from_ref(ref);
                    fallback_col = col + 1;
                    if (static_cast<int>(row.size()) <= col) row.resize(col + 1);

                    std::string ctype = cnode.attr("t");
                    int style_idx = std::atoi(cnode.attr("s").c_str());
                    bool is_dt = style_idx >= 0 && style_idx < static_cast<int>(xf_is_date.size()) && xf_is_date[style_idx];

                    CellValue cv;
                    if (ctype == "inlineStr") {
                        cv.kind = CellValue::Kind::String;
                        if (const XmlNode* is = cnode.child("is")) collect_text(*is, cv.text);
                    } else if (ctype == "s") {
                        if (const XmlNode* v = cnode.child("v")) {
                            int idx = std::atoi(v->text.c_str());
                            if (idx >= 0 && idx < static_cast<int>(shared.size())) {
                                cv.kind = CellValue::Kind::String;
                                cv.text = shared[idx];
                            }
                        }
                    } else if (ctype == "str" || ctype == "e") {
                        if (const XmlNode* v = cnode.child("v")) {
                            cv.kind = CellValue::Kind::String;
                            cv.text = v->text;
                        }
                    } else if (ctype == "b") {
                        if (const XmlNode* v = cnode.child("v")) {
                            cv.kind = CellValue::Kind::Bool;
                            cv.number = (v->text == "1") ? 1.0 : 0.0;
                        }
                    } else {
                        if (const XmlNode* v = cnode.child("v")) {
                            if (!v->text.empty()) {
                                char* endp = nullptr;
                                double num_val = std::strtod(v->text.c_str(), &endp);
                                if (endp != v->text.c_str()) {
                                    cv.kind = CellValue::Kind::Number;
                                    cv.number = num_val;
                                    cv.text = v->text;
                                    cv.is_date = is_dt;
                                } else {
                                    cv.kind = CellValue::Kind::String;
                                    cv.text = v->text;
                                }
                            }
                        }
                    }
                    row[col] = std::move(cv);
                }
                sd.rows.push_back(std::move(row));
            }
        }
        wb.names_.push_back(sd.name);
        wb.sheets_.push_back(std::move(sd));
    }
    return wb;
}

const SheetData& WorkbookReader::sheet(size_t index) const {
    if (index >= sheets_.size()) throw std::runtime_error("Sheet index out of range.");
    return sheets_[index];
}

const SheetData& WorkbookReader::sheet_by_name(const std::string& name) const {
    for (const auto& s : sheets_) {
        if (s.name == name) return s;
    }
    throw std::runtime_error("Sheet not found: " + name);
}

// --- Writer ---

bool Style::operator==(const Style& o) const {
    return font_name == o.font_name &&
           font_size == o.font_size &&
           bold == o.bold &&
           italic == o.italic &&
           font_color == o.font_color &&
           fill_color == o.fill_color &&
           border_thin == o.border_thin &&
           border_color == o.border_color &&
           h_align == o.h_align &&
           v_align == o.v_align &&
           wrap_text == o.wrap_text &&
           num_fmt == o.num_fmt;
}

void WriteSheet::set_cell(int row, int col, const WriteCell& cell) {
    cells_[{row, col}] = cell;
    if (row > max_row_) max_row_ = row;
    if (col > max_col_) max_col_ = col;
}

void WriteSheet::set_string(int row, int col, const std::string& val, const Style& st) {
    WriteCell c;
    c.kind = WriteCell::Kind::String;
    c.text = val;
    c.style = st;
    set_cell(row, col, c);
}

void WriteSheet::set_number(int row, int col, double val, const Style& st) {
    WriteCell c;
    c.kind = WriteCell::Kind::Number;
    c.number = val;
    c.style = st;
    set_cell(row, col, c);
}

void WriteSheet::set_formula(int row, int col, const std::string& formula_no_eq, const Style& st) {
    WriteCell c;
    c.kind = WriteCell::Kind::Formula;
    c.text = formula_no_eq;
    c.style = st;
    set_cell(row, col, c);
}

void WriteSheet::set_style(int row, int col, const Style& st) {
    auto it = cells_.find({row, col});
    if (it == cells_.end()) {
        WriteCell c;
        c.kind = WriteCell::Kind::Empty;
        c.style = st;
        set_cell(row, col, c);
    } else {
        it->second.style = st;
    }
}

void WriteSheet::set_col_width(int col, double width) {
    col_widths_[col] = width;
}

void WriteSheet::merge_cells(int r1, int c1, int r2, int c2) {
    merges_.push_back({r1, c1, r2, c2});
}

void WriteSheet::freeze_panes(int row, int col) {
    freeze_row_ = row;
    freeze_col_ = col;
}

void WriteSheet::set_auto_filter(const std::string& ref) {
    auto_filter_ = ref;
}

void WriteSheet::set_landscape(bool landscape) {
    landscape_ = landscape;
}

void WriteSheet::set_fit_to_page(int width, int height) {
    fit_to_page_ = true;
    fit_width_ = width;
    fit_height_ = height;
}

void WriteSheet::set_print_title_rows(const std::string& rows_ref) {
    print_title_rows_ = rows_ref;
}

WriteSheet& WorkbookWriter::add_sheet(const std::string& name) {
    // Excel sheet names max 31 chars, no []:*?/\ chars
    std::string clean;
    for (char c : name) {
        if (c == '[' || c == ']' || c == ':' || c == '*' || c == '?' || c == '/' || c == '\\') {
            clean.push_back('_');
        } else {
            clean.push_back(c);
        }
    }
    if (clean.size() > 31) clean.resize(31);
    if (clean.empty()) clean = "Sheet";
    sheets_.emplace_back(clean);
    return sheets_.back();
}

void WorkbookWriter::save(const std::wstring& path) const {
    if (sheets_.empty()) throw std::runtime_error("Cannot save empty workbook.");

    // Build style table
    std::vector<Style> styles;
    styles.push_back(Style{}); // index 0 = default

    auto get_style_idx = [&](const Style& st) -> int {
        for (size_t i = 0; i < styles.size(); ++i) {
            if (styles[i] == st) return static_cast<int>(i);
        }
        styles.push_back(st);
        return static_cast<int>(styles.size() - 1);
    };

    // Pre-register all styles
    for (const auto& sh : sheets_) {
        for (const auto& kv : sh.cells()) {
            get_style_idx(kv.second.style);
        }
    }

    // Deduplicate fonts, fills, borders, numFmts
    struct FontKey { std::string name; double size; bool bold; bool italic; std::string color; };
    std::vector<FontKey> fonts;
    std::vector<std::string> fills = {"__none__", "__gray125__"};
    std::vector<std::pair<bool, std::string>> borders = {{false, ""}};
    std::unordered_map<std::string, int> custom_fmts;
    int next_numfmt_id = 164;

    auto find_or_add_font = [&](const Style& s) -> int {
        for (size_t i = 0; i < fonts.size(); ++i) {
            if (fonts[i].name == s.font_name && fonts[i].size == s.font_size &&
                fonts[i].bold == s.bold && fonts[i].italic == s.italic && fonts[i].color == s.font_color)
                return static_cast<int>(i);
        }
        fonts.push_back({s.font_name, s.font_size, s.bold, s.italic, s.font_color});
        return static_cast<int>(fonts.size() - 1);
    };
    auto find_or_add_fill = [&](const Style& s) -> int {
        if (s.fill_color.empty()) return 0;
        for (size_t i = 2; i < fills.size(); ++i) {
            if (fills[i] == s.fill_color) return static_cast<int>(i);
        }
        fills.push_back(s.fill_color);
        return static_cast<int>(fills.size() - 1);
    };
    auto find_or_add_border = [&](const Style& s) -> int {
        if (!s.border_thin) return 0;
        for (size_t i = 1; i < borders.size(); ++i) {
            if (borders[i].first && borders[i].second == s.border_color) return static_cast<int>(i);
        }
        borders.push_back({true, s.border_color});
        return static_cast<int>(borders.size() - 1);
    };
    auto get_numfmt_id = [&](const std::string& fmt) -> int {
        if (fmt.empty()) return 0;
        auto it = custom_fmts.find(fmt);
        if (it != custom_fmts.end()) return it->second;
        int id = next_numfmt_id++;
        custom_fmts[fmt] = id;
        return id;
    };

    struct XfRec { int font_id, fill_id, border_id, numfmt_id; std::string h_align, v_align; bool wrap; };
    std::vector<XfRec> xfs;
    for (const auto& st : styles) {
        xfs.push_back({find_or_add_font(st), find_or_add_fill(st), find_or_add_border(st),
                       get_numfmt_id(st.num_fmt), st.h_align, st.v_align, st.wrap_text});
    }

    // Build styles.xml
    std::ostringstream sxml;
    sxml << "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
         << "<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">\n";
    if (!custom_fmts.empty()) {
        sxml << "<numFmts count=\"" << custom_fmts.size() << "\">";
        for (const auto& kv : custom_fmts) {
            sxml << "<numFmt numFmtId=\"" << kv.second << "\" formatCode=\"" << xml_escape(kv.first) << "\"/>";
        }
        sxml << "</numFmts>\n";
    }
    sxml << "<fonts count=\"" << fonts.size() << "\">";
    for (const auto& f : fonts) {
        sxml << "<font>";
        if (f.bold) sxml << "<b/>";
        if (f.italic) sxml << "<i/>";
        sxml << "<sz val=\"" << f.size << "\"/>"
             << "<color rgb=\"FF" << f.color << "\"/>"
             << "<name val=\"" << xml_escape(f.name) << "\"/>"
             << "</font>";
    }
    sxml << "</fonts>\n<fills count=\"" << fills.size() << "\">"
         << "<fill><patternFill patternType=\"none\"/></fill>"
         << "<fill><patternFill patternType=\"gray125\"/></fill>";
    for (size_t i = 2; i < fills.size(); ++i) {
        sxml << "<fill><patternFill patternType=\"solid\"><fgColor rgb=\"FF" << fills[i] << "\"/></patternFill></fill>";
    }
    sxml << "</fills>\n<borders count=\"" << borders.size() << "\">"
         << "<border><left/><right/><top/><bottom/><diagonal/></border>";
    for (size_t i = 1; i < borders.size(); ++i) {
        const std::string& bc = borders[i].second;
        sxml << "<border>"
             << "<left style=\"thin\"><color rgb=\"FF" << bc << "\"/></left>"
             << "<right style=\"thin\"><color rgb=\"FF" << bc << "\"/></right>"
             << "<top style=\"thin\"><color rgb=\"FF" << bc << "\"/></top>"
             << "<bottom style=\"thin\"><color rgb=\"FF" << bc << "\"/></bottom>"
             << "<diagonal/></border>";
    }
    sxml << "</borders>\n<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>\n"
         << "<cellXfs count=\"" << xfs.size() << "\">";
    for (const auto& x : xfs) {
        sxml << "<xf numFmtId=\"" << x.numfmt_id << "\" fontId=\"" << x.font_id
             << "\" fillId=\"" << x.fill_id << "\" borderId=\"" << x.border_id << "\" xfId=\"0\"";
        if (x.font_id > 0) sxml << " applyFont=\"1\"";
        if (x.fill_id > 0) sxml << " applyFill=\"1\"";
        if (x.border_id > 0) sxml << " applyBorder=\"1\"";
        if (x.numfmt_id > 0) sxml << " applyNumberFormat=\"1\"";
        bool has_align = !x.h_align.empty() || !x.v_align.empty() || x.wrap;
        if (has_align) {
            sxml << " applyAlignment=\"1\"><alignment";
            if (!x.h_align.empty()) sxml << " horizontal=\"" << x.h_align << "\"";
            if (!x.v_align.empty()) sxml << " vertical=\"" << x.v_align << "\"";
            if (x.wrap) sxml << " wrapText=\"1\"";
            sxml << "/></xf>";
        } else {
            sxml << "/>";
        }
    }
    sxml << "</cellXfs>\n</styleSheet>";

    ZipWriter zip;

    // [Content_Types].xml
    std::ostringstream ct;
    ct << "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
       << "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">"
       << "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>"
       << "<Default Extension=\"xml\" ContentType=\"application/xml\"/>"
       << "<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>"
       << "<Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/>";
    for (size_t i = 0; i < sheets_.size(); ++i) {
        ct << "<Override PartName=\"/xl/worksheets/sheet" << (i + 1)
           << ".xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>";
    }
    ct << "</Types>";
    zip.add("[Content_Types].xml", ct.str());

    zip.add("_rels/.rels",
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
            "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
            "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/>"
            "</Relationships>");

    // xl/workbook.xml & xl/_rels/workbook.xml.rels
    std::ostringstream wb, wbrels, def_names;
    wb << "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
       << "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" "
       << "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><sheets>";
    wbrels << "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
           << "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">";

    bool has_def_names = false;
    for (size_t i = 0; i < sheets_.size(); ++i) {
        const auto& sh = sheets_[i];
        wb << "<sheet name=\"" << xml_escape(sh.name()) << "\" sheetId=\"" << (i + 1)
           << "\" r:id=\"rId" << (i + 1) << "\"/>";
        wbrels << "<Relationship Id=\"rId" << (i + 1)
               << "\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet"
               << (i + 1) << ".xml\"/>";
        if (!sh.print_title_rows().empty()) {
            if (!has_def_names) {
                def_names << "<definedNames>";
                has_def_names = true;
            }
            std::string ptr = sh.print_title_rows(); // e.g. "4:4"
            size_t colon = ptr.find(':');
            std::string r1 = colon == std::string::npos ? ptr : ptr.substr(0, colon);
            std::string r2 = colon == std::string::npos ? ptr : ptr.substr(colon + 1);
            def_names << "<definedName name=\"_xlnm.Print_Titles\" localSheetId=\"" << i << "\">'"
                      << xml_escape(sh.name()) << "'!$" << r1 << ":$" << r2 << "</definedName>";
        }
    }
    wb << "</sheets>";
    if (has_def_names) wb << def_names.str() << "</definedNames>";
    wb << "</workbook>";

    wbrels << "<Relationship Id=\"rId" << (sheets_.size() + 1)
           << "\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>"
           << "</Relationships>";

    zip.add("xl/workbook.xml", wb.str());
    zip.add("xl/_rels/workbook.xml.rels", wbrels.str());
    zip.add("xl/styles.xml", sxml.str());

    // Worksheets
    for (size_t i = 0; i < sheets_.size(); ++i) {
        const auto& sh = sheets_[i];
        std::ostringstream xs;
        xs << "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
           << "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">\n";
        if (sh.fit_to_page()) {
            xs << "<sheetPr><pageSetUpPr fitToPage=\"1\"/></sheetPr>\n";
        }
        if (sh.freeze_row() > 1 || sh.freeze_col() > 1) {
            int y_split = sh.freeze_row() > 1 ? sh.freeze_row() - 1 : 0;
            int x_split = sh.freeze_col() > 1 ? sh.freeze_col() - 1 : 0;
            std::string tl = col_letter(std::max(1, sh.freeze_col())) + std::to_string(std::max(1, sh.freeze_row()));
            std::string active = (x_split > 0 && y_split > 0) ? "bottomRight" : (y_split > 0 ? "bottomLeft" : "topRight");
            xs << "<sheetViews><sheetView workbookViewId=\"0\"><pane";
            if (x_split > 0) xs << " xSplit=\"" << x_split << "\"";
            if (y_split > 0) xs << " ySplit=\"" << y_split << "\"";
            xs << " topLeftCell=\"" << tl << "\" activePane=\"" << active << "\" state=\"frozen\"/></sheetView></sheetViews>\n";
        }
        if (!sh.col_widths().empty()) {
            xs << "<cols>";
            for (const auto& kv : sh.col_widths()) {
                xs << "<col min=\"" << kv.first << "\" max=\"" << kv.first
                   << "\" width=\"" << kv.second << "\" customWidth=\"1\"/>";
            }
            xs << "</cols>\n";
        }

        xs << "<sheetData>";
        int cur_row = -1;
        for (const auto& kv : sh.cells()) {
            int r = kv.first.first;
            int c = kv.first.second;
            const WriteCell& cell = kv.second;
            if (r != cur_row) {
                if (cur_row != -1) xs << "</row>";
                xs << "<row r=\"" << r << "\">";
                cur_row = r;
            }
            std::string ref = col_letter(c) + std::to_string(r);
            int si = get_style_idx(cell.style);
            if (cell.kind == WriteCell::Kind::Empty) {
                xs << "<c r=\"" << ref << "\" s=\"" << si << "\"/>";
            } else if (cell.kind == WriteCell::Kind::String) {
                xs << "<c r=\"" << ref << "\" s=\"" << si << "\" t=\"inlineStr\"><is><t";
                if (!cell.text.empty() && (cell.text.front() == ' ' || cell.text.back() == ' ')) {
                    xs << " xml:space=\"preserve\"";
                }
                xs << ">" << xml_escape(cell.text) << "</t></is></c>";
            } else if (cell.kind == WriteCell::Kind::Number) {
                xs << "<c r=\"" << ref << "\" s=\"" << si << "\"><v>" << std::setprecision(15) << cell.number << "</v></c>";
            } else if (cell.kind == WriteCell::Kind::Formula) {
                xs << "<c r=\"" << ref << "\" s=\"" << si << "\"><f>" << xml_escape(cell.text) << "</f></c>";
            }
        }
        if (cur_row != -1) xs << "</row>";
        xs << "</sheetData>\n";

        if (!sh.auto_filter().empty()) {
            xs << "<autoFilter ref=\"" << sh.auto_filter() << "\"/>\n";
        }
        if (!sh.merges().empty()) {
            xs << "<mergeCells count=\"" << sh.merges().size() << "\">";
            for (const auto& m : sh.merges()) {
                xs << "<mergeCell ref=\"" << col_letter(m.c1) << m.r1 << ":" << col_letter(m.c2) << m.r2 << "\"/>";
            }
            xs << "</mergeCells>\n";
        }
        if (sh.landscape() || sh.fit_to_page()) {
            xs << "<pageSetup";
            if (sh.landscape()) xs << " orientation=\"landscape\"";
            if (sh.fit_to_page()) xs << " fitToWidth=\"" << sh.fit_width() << "\" fitToHeight=\"" << sh.fit_height() << "\"";
            xs << "/>\n";
        }
        xs << "</worksheet>";

        zip.add("xl/worksheets/sheet" + std::to_string(i + 1) + ".xml", xs.str());
    }

    write_file_bytes(path, zip.build());
}

} // namespace xlsx
