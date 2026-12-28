#include "aspose/cells_foss/XmlElement.h"
#include "aspose/cells_foss/XmlDocument.h"

#include <algorithm>
#include <cctype>
#include <cstdint>
#include <cstring>
#include <map>
#include <optional>
#include <stdexcept>
#include <string>
#include <string_view>
#include <unordered_map>
#include <unordered_set>
#include <utility>
#include <vector>

namespace Aspose {
namespace Cells_FOSS {

namespace {

constexpr std::string_view kXmlNamespaceUri = "http://www.w3.org/XML/1998/namespace";
constexpr int kMaxElementNestingDepth = 256;

// Parses a Clark notation name {uri}localname into its parts.
// Returns (uri, localName). If no braces, uri is empty.
std::pair<std::string_view, std::string_view> ParseClarkName(
    std::string_view qualifiedName)
{
    if (!qualifiedName.empty() && qualifiedName[0] == '{') {
        const auto close = qualifiedName.find('}');
        if (close != std::string_view::npos) {
            return {qualifiedName.substr(1, close - 1),
                    qualifiedName.substr(close + 1)};
        }
    }
    return {{}, qualifiedName};
}

std::optional<std::string_view> StandardPrefixForUri(std::string_view uri)
{
    if (uri == kXmlNamespaceUri) return "xml";
    if (uri == "http://schemas.openxmlformats.org/officeDocument/2006/relationships") return "r";
    if (uri == "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing") return "xdr";
    if (uri == "http://schemas.openxmlformats.org/drawingml/2006/main") return "a";
    if (uri == "http://schemas.openxmlformats.org/drawingml/2006/chart") return "c";
    if (uri == "http://schemas.openxmlformats.org/markup-compatibility/2006") return "mc";
    if (uri == "http://schemas.microsoft.com/office/drawing/2010/main") return "a14";
    if (uri == "http://schemas.microsoft.com/office/drawing/2014/chartex") return "cx";
    if (uri == "http://schemas.microsoft.com/office/drawing/2012/chart") return "c15";
    if (uri == "http://www.w3.org/2001/XMLSchema-instance") return "xsi";
    return std::nullopt;
}

void EscapeAttrValue(std::string& out, std::string_view value)
{
    for (const char c : value) {
        switch (c) {
        case '&':  out += "&amp;";  break;
        case '<':  out += "&lt;";   break;
        case '>':  out += "&gt;";   break;
        case '"':  out += "&quot;"; break;
        case '\r': out += "&#xD;";  break;
        case '\n': out += "&#xA;";  break;
        case '\t': out += "&#x9;";  break;
        default:   out += c;        break;
        }
    }
}

void EscapeTextContent(std::string& out, std::string_view value)
{
    for (const char c : value) {
        switch (c) {
        case '&':  out += "&amp;"; break;
        case '<':  out += "&lt;";  break;
        case '>':  out += "&gt;";  break;
        default:   out += c;       break;
        }
    }
}

struct SerializeScope {
    std::string defaultNs;
    std::map<std::string, std::string> prefixToUri;
    std::unordered_map<std::string, std::string> uriToPrefix;

    static SerializeScope Root()
    {
        SerializeScope scope;
        scope.prefixToUri["xml"] = std::string(kXmlNamespaceUri);
        scope.uriToPrefix[std::string(kXmlNamespaceUri)] = "xml";
        return scope;
    }

    void BindPrefix(const std::string& prefix, const std::string& uri)
    {
        prefixToUri[prefix] = uri;
        uriToPrefix[uri] = prefix;
    }

    std::optional<std::string> FindPrefixForUri(std::string_view uri) const
    {
        if (uri == kXmlNamespaceUri) {
            return std::string("xml");
        }
        const std::string uriKey(uri);
        const auto fast = uriToPrefix.find(uriKey);
        if (fast != uriToPrefix.end()) {
            const auto check = prefixToUri.find(fast->second);
            if (check != prefixToUri.end() && check->second == uriKey) {
                return fast->second;
            }
        }
        // Fallback deterministic scan if a previously cached prefix was rebound.
        for (const auto& [prefix, boundUri] : prefixToUri) {
            if (boundUri == uriKey) {
                return prefix;
            }
        }
        return std::nullopt;
    }
};

std::string AllocatePrefix(
    const SerializeScope& scope,
    std::string_view uri,
    int& genCounter,
    const std::unordered_set<std::string>* reservedPrefixes = nullptr)
{
    auto isUsed = [&](const std::string& p) {
        if (scope.prefixToUri.find(p) != scope.prefixToUri.end()) {
            return true;
        }
        if (reservedPrefixes != nullptr &&
            reservedPrefixes->find(p) != reservedPrefixes->end()) {
            return true;
        }
        return false;
    };

    if (auto stdPrefix = StandardPrefixForUri(uri); stdPrefix.has_value()) {
        std::string candidate(*stdPrefix);
        if (candidate != "xml" && !isUsed(candidate)) {
            return candidate;
        }
    }

    while (true) {
        std::string candidate = "ns" + std::to_string(genCounter++);
        if (!isUsed(candidate)) {
            return candidate;
        }
    }
}

void SerializeElementImpl(
    std::string& out,
    const XmlElement& elem,
    const SerializeScope& parentScope,
    int& genCounter,
    const std::vector<std::pair<std::string, std::string>>* extraRootDecls = nullptr)
{
    SerializeScope scope = parentScope;

    bool hasExplicitDefaultXmlns = false;
    std::vector<std::pair<std::string, std::string>> explicitNsDecls;
    std::vector<std::pair<std::string, std::string>> normalAttrs;
    std::unordered_set<std::string> explicitPrefixes;

    const auto attrs = elem.GetAttributes();
    explicitNsDecls.reserve(attrs.size());
    normalAttrs.reserve(attrs.size());

    // First pass: apply explicit xmlns / xmlns:* attributes on this element to scope.
    for (const auto& [name, value] : attrs) {
        if (name == "xmlns") {
            hasExplicitDefaultXmlns = true;
            scope.defaultNs = value;
            explicitNsDecls.emplace_back(name, value);
        } else if (name.size() > 6 && name.compare(0, 6, "xmlns:") == 0) {
            const std::string prefix = name.substr(6);
            if (prefix == "xml") {
                // Built-in xml prefix must never be emitted as xmlns:xml.
                continue;
            }
            explicitPrefixes.insert(prefix);
            scope.BindPrefix(prefix, value);
            explicitNsDecls.emplace_back(name, value);
        } else {
            normalAttrs.emplace_back(name, value);
        }
    }

    std::vector<std::pair<std::string, std::string>> synthNsDecls;

    // Apply any fragment-root hoisted namespace declarations (from ToXmlString).
    if (extraRootDecls != nullptr) {
        for (const auto& [name, value] : *extraRootDecls) {
            if (name == "xmlns") {
                if (!hasExplicitDefaultXmlns) {
                    hasExplicitDefaultXmlns = true;
                    scope.defaultNs = value;
                    synthNsDecls.emplace_back(name, value);
                }
            } else if (name.size() > 6 && name.compare(0, 6, "xmlns:") == 0) {
                const std::string prefix = name.substr(6);
                if (prefix != "xml" && explicitPrefixes.find(prefix) == explicitPrefixes.end()) {
                    explicitPrefixes.insert(prefix);
                    scope.BindPrefix(prefix, value);
                    synthNsDecls.emplace_back(name, value);
                }
            }
        }
    }

    // Resolve this element's own tag name and synthesize xmlns if needed.
    auto [elemUri, elemLocal] = ParseClarkName(elem.GetName());
    std::string tag;
    if (elemUri.empty()) {
        if (!scope.defaultNs.empty()) {
            // Reset inherited default namespace so this element stays unnamespaced.
            if (!hasExplicitDefaultXmlns) {
                hasExplicitDefaultXmlns = true;
                scope.defaultNs.clear();
                synthNsDecls.emplace_back("xmlns", std::string());
            }
        }
        tag = std::string(elemLocal);
    } else if (elemUri == scope.defaultNs) {
        tag = std::string(elemLocal);
    } else {
        if (auto existingPrefix = scope.FindPrefixForUri(elemUri); existingPrefix.has_value()) {
            tag = *existingPrefix + ":" + std::string(elemLocal);
        } else if (!hasExplicitDefaultXmlns) {
            hasExplicitDefaultXmlns = true;
            scope.defaultNs = std::string(elemUri);
            synthNsDecls.emplace_back("xmlns", std::string(elemUri));
            tag = std::string(elemLocal);
        } else {
            const std::string newPrefix = AllocatePrefix(scope, elemUri, genCounter);
            scope.BindPrefix(newPrefix, std::string(elemUri));
            synthNsDecls.emplace_back("xmlns:" + newPrefix, std::string(elemUri));
            tag = newPrefix + ":" + std::string(elemLocal);
        }
    }

    // Resolve normal attributes, synthesizing xmlns:prefix for unbound Clark attributes.
    std::vector<std::pair<std::string, std::string>> resolvedAttrs;
    resolvedAttrs.reserve(normalAttrs.size());
    for (const auto& [name, value] : normalAttrs) {
        if (!name.empty() && name[0] == '{') {
            auto [attrUri, attrLocal] = ParseClarkName(name);
            if (attrUri.empty()) {
                resolvedAttrs.emplace_back(std::string(attrLocal), value);
            } else {
                auto prefix = scope.FindPrefixForUri(attrUri);
                if (!prefix.has_value()) {
                    const std::string newPrefix = AllocatePrefix(scope, attrUri, genCounter);
                    scope.BindPrefix(newPrefix, std::string(attrUri));
                    synthNsDecls.emplace_back("xmlns:" + newPrefix, std::string(attrUri));
                    prefix = newPrefix;
                }
                resolvedAttrs.emplace_back(*prefix + ":" + std::string(attrLocal), value);
            }
        } else {
            resolvedAttrs.emplace_back(name, value);
        }
    }

    // Write start tag.
    out += '<';
    out += tag;

    for (const auto& [name, value] : synthNsDecls) {
        out += ' ';
        out += name;
        out += "=\"";
        EscapeAttrValue(out, value);
        out += '"';
    }
    for (const auto& [name, value] : explicitNsDecls) {
        out += ' ';
        out += name;
        out += "=\"";
        EscapeAttrValue(out, value);
        out += '"';
    }
    for (const auto& [name, value] : resolvedAttrs) {
        out += ' ';
        out += name;
        out += "=\"";
        EscapeAttrValue(out, value);
        out += '"';
    }

    const auto children = elem.GetChildNodes();
    if (children.empty()) {
        out += " />";
    } else {
        out += '>';
        for (const auto& child : children) {
            if (child.IsNull()) {
                continue;
            }
            if (child.IsTextNode()) {
                EscapeTextContent(out, child.GetValue());
            } else {
                SerializeElementImpl(out, child, scope, genCounter, nullptr);
            }
        }
        out += "</";
        out += tag;
        out += '>';
    }
}

struct SubtreeNsNeeds {
    std::vector<std::string> elemUris;
    std::unordered_set<std::string> elemUriSet;
    std::vector<std::string> attrUris;
    std::unordered_set<std::string> attrUriSet;
    std::unordered_set<std::string> usedPrefixes;
};

void CollectSubtreeUndeclaredNamespaces(
    const XmlElement& elem,
    const SerializeScope& parentScope,
    SubtreeNsNeeds& needs)
{
    SerializeScope scope = parentScope;
    const auto attrs = elem.GetAttributes();

    for (const auto& [name, value] : attrs) {
        if (name == "xmlns") {
            scope.defaultNs = value;
        } else if (name.size() > 6 && name.compare(0, 6, "xmlns:") == 0) {
            const std::string prefix = name.substr(6);
            if (prefix != "xml") {
                scope.BindPrefix(prefix, value);
                needs.usedPrefixes.insert(prefix);
            }
        }
    }

    auto [elemUri, elemLocal] = ParseClarkName(elem.GetName());
    (void)elemLocal;
    if (!elemUri.empty() && elemUri != kXmlNamespaceUri) {
        if (elemUri != scope.defaultNs && !scope.FindPrefixForUri(elemUri).has_value()) {
            const std::string uriStr(elemUri);
            if (needs.elemUriSet.insert(uriStr).second) {
                needs.elemUris.push_back(uriStr);
            }
        }
    }

    for (const auto& [name, value] : attrs) {
        (void)value;
        if (!name.empty() && name[0] == '{') {
            auto [attrUri, attrLocal] = ParseClarkName(name);
            (void)attrLocal;
            if (!attrUri.empty() && attrUri != kXmlNamespaceUri &&
                !scope.FindPrefixForUri(attrUri).has_value()) {
                const std::string uriStr(attrUri);
                if (needs.attrUriSet.insert(uriStr).second) {
                    needs.attrUris.push_back(uriStr);
                }
            }
        }
    }

    for (const auto& child : elem.GetChildNodes()) {
        if (!child.IsNull() && !child.IsTextNode()) {
            CollectSubtreeUndeclaredNamespaces(child, scope, needs);
        }
    }
}

class XmlParser {
public:
    explicit XmlParser(const uint8_t* data, size_t length)
        : _data(reinterpret_cast<const char*>(data))
        , _len(length)
        , _pos(0)
    {
        // Strip optional UTF-8 BOM (EF BB BF).
        if (_len >= 3 &&
            static_cast<unsigned char>(_data[0]) == 0xEF &&
            static_cast<unsigned char>(_data[1]) == 0xBB &&
            static_cast<unsigned char>(_data[2]) == 0xBF) {
            _pos = 3;
        }
    }

    std::shared_ptr<XmlNodeData> Parse()
    {
        SkipMisc();
        if (!HasMore() || Peek() != '<') {
            throw std::runtime_error("XML: no root element found");
        }
        auto root = ParseElement(std::string(), 1);
        if (!root) {
            throw std::runtime_error("XML: no root element found");
        }
        SkipMisc();
        if (HasMore()) {
            throw std::runtime_error("XML: unexpected trailing content after root element");
        }
        return root;
    }

private:
    const char* _data;
    size_t _len;
    size_t _pos;

    struct NsScope {
        std::unordered_map<std::string, std::string> prefixMap;
        std::string defaultNs;
    };

    std::vector<NsScope> _nsStack;
    std::string _currentDefaultNs;

    char Peek() const noexcept
    {
        return _pos < _len ? _data[_pos] : '\0';
    }

    char Advance() noexcept
    {
        return _pos < _len ? _data[_pos++] : '\0';
    }

    bool HasMore() const noexcept
    {
        return _pos < _len;
    }

    bool Match(const char* s) const noexcept
    {
        const size_t slen = std::strlen(s);
        if (_pos + slen > _len) {
            return false;
        }
        return std::strncmp(_data + _pos, s, slen) == 0;
    }

    size_t SkipWhitespace() noexcept
    {
        const size_t start = _pos;
        while (HasMore() && std::isspace(static_cast<unsigned char>(Peek()))) {
            Advance();
        }
        return _pos - start;
    }

    void SkipProcessingInstruction()
    {
        _pos += 2; // "<?"
        while (HasMore() && !Match("?>")) {
            Advance();
        }
        if (!Match("?>")) {
            throw std::runtime_error("XML: unterminated processing instruction");
        }
        _pos += 2;
    }

    void SkipComment()
    {
        _pos += 4; // "<!--"
        while (HasMore() && !Match("-->")) {
            Advance();
        }
        if (!Match("-->")) {
            throw std::runtime_error("XML: unterminated comment");
        }
        _pos += 3;
    }

    void SkipMisc()
    {
        while (HasMore()) {
            SkipWhitespace();
            if (Match("<?")) {
                SkipProcessingInstruction();
            } else if (Match("<!--")) {
                SkipComment();
            } else {
                break;
            }
        }
    }

    std::optional<std::string> LookupPrefix(const std::string& prefix) const
    {
        if (prefix == "xml") {
            return std::string(kXmlNamespaceUri);
        }
        for (auto it = _nsStack.rbegin(); it != _nsStack.rend(); ++it) {
            const auto found = it->prefixMap.find(prefix);
            if (found != it->prefixMap.end()) {
                return found->second;
            }
        }
        return std::nullopt;
    }

    std::shared_ptr<XmlNodeData> ParseElement(const std::string& parentDefaultNs, int depth)
    {
        if (depth > kMaxElementNestingDepth) {
            throw std::runtime_error("XML: maximum element nesting depth exceeded");
        }
        if (!HasMore() || Peek() != '<') {
            throw std::runtime_error("XML: expected '<' to start element");
        }
        Advance(); // '<'

        const std::string tagName = ReadName();
        if (tagName.empty()) {
            throw std::runtime_error("XML: invalid or empty element name");
        }

        // Push namespace scope.
        NsScope scope;
        scope.defaultNs = parentDefaultNs;
        _nsStack.push_back(std::move(scope));
        const std::string savedDefaultNs = _currentDefaultNs;
        _currentDefaultNs = parentDefaultNs;

        // First collect all raw attributes so namespace declarations on this
        // element apply to every attribute on the same start tag regardless of order.
        std::vector<std::pair<std::string, std::string>> rawAttrs;
        while (HasMore()) {
            const size_t wsCount = SkipWhitespace();
            if (!HasMore()) {
                throw std::runtime_error("XML: unexpected end of input inside start tag");
            }
            if (Peek() == '>' || Match("/>")) {
                break;
            }
            if (wsCount == 0) {
                throw std::runtime_error("XML: expected whitespace before attribute");
            }
            rawAttrs.push_back(ParseRawAttribute());
        }

        // Populate namespace scope from xmlns / xmlns:* declarations.
        for (const auto& [rawName, rawValue] : rawAttrs) {
            if (rawName == "xmlns") {
                _currentDefaultNs = rawValue;
                _nsStack.back().defaultNs = rawValue;
            } else if (rawName.size() > 6 && rawName.compare(0, 6, "xmlns:") == 0) {
                const std::string prefix = rawName.substr(6);
                if (prefix.empty()) {
                    throw std::runtime_error("XML: empty namespace prefix in xmlns declaration");
                }
                _nsStack.back().prefixMap[prefix] = rawValue;
            }
        }

        auto node = std::make_shared<XmlNodeData>();
        node->qualifiedName = ResolveElementName(tagName);
        node->attributes.reserve(rawAttrs.size());

        // Resolve attribute names against active namespace scope.
        for (auto& [rawName, rawValue] : rawAttrs) {
            XmlNodeData::Attr attr;
            if (rawName == "xmlns" ||
                (rawName.size() > 6 && rawName.compare(0, 6, "xmlns:") == 0)) {
                attr.localName = std::move(rawName);
            } else {
                const auto colonPos = rawName.find(':');
                if (colonPos != std::string::npos) {
                    const std::string prefix = rawName.substr(0, colonPos);
                    const std::string local = rawName.substr(colonPos + 1);
                    if (prefix.empty() || local.empty() || local.find(':') != std::string::npos) {
                        throw std::runtime_error("XML: malformed qualified attribute name '" + rawName + "'");
                    }
                    const auto uri = LookupPrefix(prefix);
                    if (!uri.has_value()) {
                        throw std::runtime_error("XML: undeclared namespace prefix on attribute '" + rawName + "'");
                    }
                    attr.localName = "{" + *uri + "}" + local;
                } else {
                    // Unprefixed attributes have no default namespace in XML 1.0.
                    attr.localName = std::move(rawName);
                }
            }
            attr.value = std::move(rawValue);
            node->attributes.push_back(std::move(attr));
        }

        // Self-closing tag.
        if (Match("/>")) {
            _pos += 2;
            _nsStack.pop_back();
            _currentDefaultNs = savedDefaultNs;
            return node;
        }

        if (!HasMore() || Peek() != '>') {
            throw std::runtime_error("XML: expected '>' at end of start tag");
        }
        Advance(); // '>'

        // Parse element content.
        ParseContent(node, depth);

        // Expect matching closing tag.
        if (!Match("</")) {
            throw std::runtime_error("XML: unclosed element '<" + tagName + ">'");
        }
        _pos += 2;
        const std::string closeName = ReadName();
        SkipWhitespace();
        if (!HasMore() || Peek() != '>') {
            throw std::runtime_error("XML: malformed closing tag");
        }
        Advance(); // '>'

        if (closeName != tagName) {
            throw std::runtime_error(
                "XML: mismatched closing tag '</" + closeName + ">' for '<" + tagName + ">'");
        }

        _nsStack.pop_back();
        _currentDefaultNs = savedDefaultNs;
        return node;
    }

    std::pair<std::string, std::string> ParseRawAttribute()
    {
        std::string attrName = ReadName();
        if (attrName.empty()) {
            throw std::runtime_error("XML: invalid attribute name");
        }

        SkipWhitespace();
        if (!HasMore() || Peek() != '=') {
            throw std::runtime_error("XML: expected '=' after attribute '" + attrName + "'");
        }
        Advance(); // '='
        SkipWhitespace();

        std::string attrValue = ReadAttributeValue();
        return {std::move(attrName), std::move(attrValue)};
    }

    void ParseContent(const std::shared_ptr<XmlNodeData>& node, int depth)
    {
        while (HasMore()) {
            if (Match("</")) {
                return;
            }
            if (Match("<!--")) {
                SkipComment();
                continue;
            }
            if (Match("<?")) {
                SkipProcessingInstruction();
                continue;
            }
            if (Match("<![CDATA[")) {
                _pos += 9;
                const size_t start = _pos;
                while (HasMore() && !Match("]]>")) {
                    Advance();
                }
                if (!Match("]]>")) {
                    throw std::runtime_error("XML: unterminated CDATA section");
                }
                const size_t cdataLen = _pos - start;
                _pos += 3; // "]]>"
                if (cdataLen > 0) {
                    auto textNode = std::make_shared<XmlNodeData>();
                    textNode->isTextNode = true;
                    textNode->text.assign(_data + start, cdataLen);
                    node->children.push_back(std::move(textNode));
                }
                continue;
            }
            if (Peek() == '<') {
                auto child = ParseElement(_currentDefaultNs, depth + 1);
                node->children.push_back(std::move(child));
            } else {
                std::string text = ReadTextContent();
                if (!text.empty()) {
                    auto textNode = std::make_shared<XmlNodeData>();
                    textNode->isTextNode = true;
                    textNode->text = std::move(text);
                    node->children.push_back(std::move(textNode));
                }
            }
        }
    }

    std::string ReadName()
    {
        std::string name;
        while (HasMore()) {
            const char c = Peek();
            const unsigned char uc = static_cast<unsigned char>(c);
            if (std::isalnum(uc) || c == '_' || c == ':' || c == '-' || c == '.' || uc >= 0x80) {
                name.push_back(c);
                Advance();
            } else {
                break;
            }
        }
        return name;
    }

    std::string ReadAttributeValue()
    {
        if (!HasMore()) {
            throw std::runtime_error("XML: unexpected end of input expecting attribute value");
        }
        const char quote = Advance();
        if (quote != '"' && quote != '\'') {
            throw std::runtime_error("XML: attribute value must be quoted");
        }
        std::string value;
        while (HasMore() && Peek() != quote) {
            if (Peek() == '&') {
                value.append(ReadEntity());
            } else {
                value.push_back(Advance());
            }
        }
        if (!HasMore()) {
            throw std::runtime_error("XML: unterminated attribute value");
        }
        Advance(); // closing quote
        return value;
    }

    std::string ReadTextContent()
    {
        std::string text;
        while (HasMore() && Peek() != '<') {
            if (Peek() == '&') {
                text.append(ReadEntity());
            } else {
                text.push_back(Advance());
            }
        }
        return text;
    }

    std::string ReadEntity()
    {
        Advance(); // '&'
        std::string entity;
        while (HasMore() && Peek() != ';') {
            entity.push_back(Advance());
            if (entity.size() > 32) {
                throw std::runtime_error("XML: unterminated or overly long entity reference");
            }
        }
        if (!HasMore() || Peek() != ';') {
            throw std::runtime_error("XML: unterminated entity reference");
        }
        Advance(); // ';'

        if (entity.empty()) {
            throw std::runtime_error("XML: empty entity reference");
        }
        if (entity == "amp") return {"&"};
        if (entity == "lt") return {"<"};
        if (entity == "gt") return {">"};
        if (entity == "quot") return {"\""};
        if (entity == "apos") return {"'"};

        if (entity[0] == '#') {
            uint32_t codepoint = 0;
            size_t idx = 1;
            bool isHex = false;
            if (idx < entity.size() && (entity[idx] == 'x' || entity[idx] == 'X')) {
                isHex = true;
                ++idx;
            }
            if (idx >= entity.size()) {
                throw std::runtime_error("XML: empty character reference");
            }
            for (; idx < entity.size(); ++idx) {
                const char ch = entity[idx];
                uint32_t digit = 0;
                if (ch >= '0' && ch <= '9') {
                    digit = static_cast<uint32_t>(ch - '0');
                } else if (isHex && ch >= 'a' && ch <= 'f') {
                    digit = static_cast<uint32_t>(ch - 'a' + 10);
                } else if (isHex && ch >= 'A' && ch <= 'F') {
                    digit = static_cast<uint32_t>(ch - 'A' + 10);
                } else {
                    throw std::runtime_error("XML: invalid character reference '&#" + entity.substr(1) + ";'");
                }
                codepoint = codepoint * (isHex ? 16u : 10u) + digit;
                if (codepoint > 0x10FFFFu) {
                    throw std::runtime_error("XML: character reference out of Unicode range");
                }
            }

            // Validate Unicode scalar value (0x1..0xD7FF or 0xE000..0x10FFFF).
            const bool validScalar =
                (codepoint >= 0x1u && codepoint <= 0xD7FFu) ||
                (codepoint >= 0xE000u && codepoint <= 0x10FFFFu);
            if (!validScalar) {
                throw std::runtime_error("XML: character reference is not a valid Unicode scalar");
            }

            std::string result;
            if (codepoint < 0x80u) {
                result.push_back(static_cast<char>(codepoint));
            } else if (codepoint < 0x800u) {
                result.push_back(static_cast<char>(0xC0u | (codepoint >> 6)));
                result.push_back(static_cast<char>(0x80u | (codepoint & 0x3Fu)));
            } else if (codepoint < 0x10000u) {
                result.push_back(static_cast<char>(0xE0u | (codepoint >> 12)));
                result.push_back(static_cast<char>(0x80u | ((codepoint >> 6) & 0x3Fu)));
                result.push_back(static_cast<char>(0x80u | (codepoint & 0x3Fu)));
            } else {
                result.push_back(static_cast<char>(0xF0u | (codepoint >> 18)));
                result.push_back(static_cast<char>(0x80u | ((codepoint >> 12) & 0x3Fu)));
                result.push_back(static_cast<char>(0x80u | ((codepoint >> 6) & 0x3Fu)));
                result.push_back(static_cast<char>(0x80u | (codepoint & 0x3Fu)));
            }
            return result;
        }

        return "&" + entity + ";";
    }

    std::string ResolveElementName(const std::string& tagName) const
    {
        const auto colonPos = tagName.find(':');
        if (colonPos != std::string::npos) {
            const std::string prefix = tagName.substr(0, colonPos);
            const std::string localName = tagName.substr(colonPos + 1);
            if (prefix.empty() || localName.empty() || localName.find(':') != std::string::npos) {
                throw std::runtime_error("XML: malformed qualified element name '" + tagName + "'");
            }
            const auto uri = LookupPrefix(prefix);
            if (!uri.has_value()) {
                throw std::runtime_error("XML: undeclared namespace prefix on element '" + tagName + "'");
            }
            return "{" + *uri + "}" + localName;
        }
        if (!_currentDefaultNs.empty()) {
            return "{" + _currentDefaultNs + "}" + tagName;
        }
        return tagName;
    }
};

}  // anonymous namespace

// ---------------------------------------------------------------------------
// XNamespace
// ---------------------------------------------------------------------------

const XNamespace XNamespace::Xml(kXmlNamespaceUri);

XNamespace::XNamespace(std::string_view uri)
    : _uri(uri)
{
}

std::string XNamespace::operator+(std::string_view localName) const
{
    if (_uri.empty()) {
        return std::string(localName);
    }
    std::string result;
    result.reserve(1 + _uri.size() + 1 + localName.size());
    result.push_back('{');
    result.append(_uri);
    result.push_back('}');
    result.append(localName);
    return result;
}

// ---------------------------------------------------------------------------
// XmlAttribute
// ---------------------------------------------------------------------------

XmlAttribute::XmlAttribute() = default;

XmlAttribute XmlAttribute::MakeAttribute(std::string value)
{
    XmlAttribute attr;
    attr._value = std::make_shared<std::string>(std::move(value));
    return attr;
}

bool XmlAttribute::IsNull() const noexcept
{
    return !_value;
}

const std::string& XmlAttribute::GetValue() const
{
    static const std::string empty;
    return _value ? *_value : empty;
}

// ---------------------------------------------------------------------------
// XmlElement
// ---------------------------------------------------------------------------

XmlElement::XmlElement() = default;
XmlElement::~XmlElement() = default;
XmlElement::XmlElement(const XmlElement&) = default;
XmlElement& XmlElement::operator=(const XmlElement&) = default;
XmlElement::XmlElement(XmlElement&&) noexcept = default;
XmlElement& XmlElement::operator=(XmlElement&&) noexcept = default;

XmlElement XmlElement::MakeElement(std::shared_ptr<XmlNodeData> node)
{
    return XmlElement(std::move(node));
}

XmlElement::XmlElement(std::shared_ptr<XmlNodeData> node)
    : _node(std::move(node))
{
}

bool XmlElement::IsNull() const noexcept
{
    return !_node;
}

const std::string& XmlElement::GetName() const
{
    static const std::string empty;
    return _node ? _node->qualifiedName : empty;
}

void XmlElement::SetName(std::string qualifiedName)
{
    if (_node) {
        _node->qualifiedName = std::move(qualifiedName);
    }
}

std::string XmlElement::GetValue() const
{
    if (!_node) {
        return {};
    }
    return CollectText();
}

std::string XmlElement::CollectText() const
{
    if (_node->isTextNode) {
        return _node->text;
    }
    std::string result;
    for (const auto& child : _node->children) {
        if (!child) {
            continue;
        }
        if (child->isTextNode) {
            result.append(child->text);
        } else {
            XmlElement childElem(child);
            result.append(childElem.CollectText());
        }
    }
    return result;
}

bool XmlElement::IsTextNode() const noexcept
{
    return _node && _node->isTextNode;
}

bool XmlElement::HasChildElements() const noexcept
{
    if (!_node) {
        return false;
    }
    for (const auto& child : _node->children) {
        if (child && !child->isTextNode) {
            return true;
        }
    }
    return false;
}

std::vector<std::pair<std::string, std::string>> XmlElement::GetAttributes() const
{
    std::vector<std::pair<std::string, std::string>> result;
    if (!_node) {
        return result;
    }
    result.reserve(_node->attributes.size());
    for (const auto& attr : _node->attributes) {
        result.emplace_back(attr.localName, attr.value);
    }
    return result;
}

std::vector<XmlElement> XmlElement::GetChildNodes() const
{
    std::vector<XmlElement> result;
    if (!_node) {
        return result;
    }
    result.reserve(_node->children.size());
    for (const auto& child : _node->children) {
        result.push_back(XmlElement(child));
    }
    return result;
}

XmlAttribute XmlElement::GetAttribute(std::string_view name) const
{
    if (!_node) {
        return XmlAttribute();
    }

    // Clark notation "{uri}local" matches ONLY the exact Clark name.
    if (!name.empty() && name[0] == '{') {
        for (const auto& attr : _node->attributes) {
            if (attr.localName == name) {
                return XmlAttribute::MakeAttribute(attr.value);
            }
        }
        return XmlAttribute();
    }

    // Bare name: first prefer an unnamespaced exact match.
    for (const auto& attr : _node->attributes) {
        if (attr.localName == name) {
            return XmlAttribute::MakeAttribute(attr.value);
        }
    }

    // Fallback for backward compatibility: first namespaced "{...}local" matching local part.
    for (const auto& attr : _node->attributes) {
        if (!attr.localName.empty() && attr.localName[0] == '{') {
            auto [uri, local] = ParseClarkName(attr.localName);
            (void)uri;
            if (local == name) {
                return XmlAttribute::MakeAttribute(attr.value);
            }
        }
    }
    return XmlAttribute();
}

std::vector<XmlElement> XmlElement::GetElements(std::string_view qualifiedName) const
{
    std::vector<XmlElement> result;
    if (!_node) {
        return result;
    }
    for (const auto& child : _node->children) {
        if (child && !child->isTextNode && child->qualifiedName == qualifiedName) {
            result.push_back(XmlElement(child));
        }
    }
    return result;
}

XmlElement XmlElement::GetElement(std::string_view qualifiedName) const
{
    if (!_node) {
        return XmlElement();
    }
    for (const auto& child : _node->children) {
        if (child && !child->isTextNode && child->qualifiedName == qualifiedName) {
            return XmlElement(child);
        }
    }
    return XmlElement();
}

std::vector<XmlElement> XmlElement::GetDescendantsAndSelf() const
{
    std::vector<XmlElement> result;
    CollectDescendants(result);
    return result;
}

void XmlElement::CollectDescendants(std::vector<XmlElement>& out) const
{
    if (!_node || _node->isTextNode) {
        return;
    }
    out.push_back(*this);
    for (const auto& child : _node->children) {
        if (child && !child->isTextNode) {
            XmlElement(child).CollectDescendants(out);
        }
    }
}

XmlElement XmlElement::MakeElement(std::string qualifiedName)
{
    auto node = std::make_shared<XmlNodeData>();
    node->qualifiedName = std::move(qualifiedName);
    return XmlElement(std::move(node));
}

XmlElement XmlElement::MakeElement(
    std::string qualifiedName,
    std::vector<std::pair<std::string, std::string>> attributes,
    std::vector<XmlElement> children)
{
    auto node = std::make_shared<XmlNodeData>();
    node->qualifiedName = std::move(qualifiedName);
    node->attributes.reserve(attributes.size());
    for (auto& attr : attributes) {
        XmlNodeData::Attr a;
        a.localName = std::move(attr.first);
        a.value = std::move(attr.second);
        node->attributes.push_back(std::move(a));
    }
    node->children.reserve(children.size());
    for (auto& child : children) {
        if (child._node) {
            node->children.push_back(child._node);
        }
    }
    return XmlElement(std::move(node));
}

XmlElement XmlElement::Parse(std::string_view xmlFragment)
{
    XmlParser parser(reinterpret_cast<const uint8_t*>(xmlFragment.data()),
                     xmlFragment.size());
    return XmlElement::MakeElement(parser.Parse());
}

void XmlElement::AddChild(const XmlElement& child)
{
    if (_node && child._node) {
        _node->children.push_back(child._node);
    }
}

void XmlElement::AddChild(XmlElement&& child)
{
    if (_node && child._node) {
        _node->children.push_back(std::move(child._node));
    }
}

bool XmlElement::RemoveChild(const XmlElement& child)
{
    if (!_node || !child._node) {
        return false;
    }
    auto it = std::find_if(_node->children.begin(), _node->children.end(),
        [&child](const std::shared_ptr<XmlNodeData>& candidate) {
            return candidate.get() == child._node.get();
        });
    if (it == _node->children.end()) {
        return false;
    }
    _node->children.erase(it);
    return true;
}

void XmlElement::ClearChildren()
{
    if (_node) {
        _node->children.clear();
    }
}

void XmlElement::SetAttribute(std::string_view name, std::string value)
{
    if (!_node) {
        return;
    }
    for (auto& attr : _node->attributes) {
        if (attr.localName == name) {
            attr.value = std::move(value);
            return;
        }
    }
    XmlNodeData::Attr attr;
    attr.localName = std::string(name);
    attr.value = std::move(value);
    _node->attributes.push_back(std::move(attr));
}

bool XmlElement::RemoveAttribute(std::string_view name)
{
    if (!_node) {
        return false;
    }
    auto it = std::find_if(_node->attributes.begin(), _node->attributes.end(),
        [name](const XmlNodeData::Attr& attr) {
            return attr.localName == name;
        });
    if (it == _node->attributes.end()) {
        return false;
    }
    _node->attributes.erase(it);
    return true;
}

std::string XmlElement::ToXmlString() const
{
    if (!_node) {
        return {};
    }
    if (_node->isTextNode) {
        std::string out;
        EscapeTextContent(out, _node->text);
        return out;
    }

    SerializeScope baseScope = SerializeScope::Root();
    SubtreeNsNeeds needs;
    CollectSubtreeUndeclaredNamespaces(*this, baseScope, needs);

    // Apply this element's explicit declarations to a planning scope so we hoist
    // every missing namespace URI onto the fragment's root start tag without duplicates.
    SerializeScope planScope = baseScope;
    bool rootHasExplicitDefault = false;
    for (const auto& [name, value] : GetAttributes()) {
        if (name == "xmlns") {
            rootHasExplicitDefault = true;
            planScope.defaultNs = value;
        } else if (name.size() > 6 && name.compare(0, 6, "xmlns:") == 0) {
            const std::string prefix = name.substr(6);
            if (prefix != "xml") {
                planScope.BindPrefix(prefix, value);
            }
        }
    }

    int genCounter = 1;
    std::vector<std::pair<std::string, std::string>> hoistedDecls;

    auto [rootUri, rootLocal] = ParseClarkName(_node->qualifiedName);
    (void)rootLocal;
    if (!rootUri.empty() && rootUri != kXmlNamespaceUri &&
        rootUri != planScope.defaultNs &&
        !planScope.FindPrefixForUri(rootUri).has_value()) {
        const std::string rootUriStr(rootUri);
        const bool isStdPrefixed = StandardPrefixForUri(rootUri).has_value();
        const bool usedByAttr = needs.attrUriSet.find(rootUriStr) != needs.attrUriSet.end();
        if (!isStdPrefixed && !usedByAttr && !rootHasExplicitDefault) {
            rootHasExplicitDefault = true;
            planScope.defaultNs = rootUriStr;
            hoistedDecls.emplace_back("xmlns", rootUriStr);
        } else {
            const std::string prefix = AllocatePrefix(planScope, rootUri, genCounter, &needs.usedPrefixes);
            planScope.BindPrefix(prefix, rootUriStr);
            hoistedDecls.emplace_back("xmlns:" + prefix, rootUriStr);
        }
    }

    for (const auto& uri : needs.elemUris) {
        if (uri == planScope.defaultNs || planScope.FindPrefixForUri(uri).has_value()) {
            continue;
        }
        const std::string prefix = AllocatePrefix(planScope, uri, genCounter, &needs.usedPrefixes);
        planScope.BindPrefix(prefix, uri);
        hoistedDecls.emplace_back("xmlns:" + prefix, uri);
    }

    for (const auto& uri : needs.attrUris) {
        if (planScope.FindPrefixForUri(uri).has_value()) {
            continue;
        }
        const std::string prefix = AllocatePrefix(planScope, uri, genCounter, &needs.usedPrefixes);
        planScope.BindPrefix(prefix, uri);
        hoistedDecls.emplace_back("xmlns:" + prefix, uri);
    }

    std::string out;
    out.reserve(256);
    SerializeElementImpl(out, *this, baseScope, genCounter, &hoistedDecls);
    return out;
}

// ---------------------------------------------------------------------------
// XmlDocument
// ---------------------------------------------------------------------------

XmlDocument::XmlDocument() = default;

bool XmlDocument::IsNull() const noexcept
{
    return _root.IsNull();
}

const XmlElement& XmlDocument::GetRoot() const
{
    return _root;
}

XmlDocument XmlDocument::Load(const std::vector<uint8_t>& data)
{
    XmlParser parser(data.data(), data.size());
    auto rootNode = parser.Parse();

    XmlDocument doc;
    doc._root = XmlElement::MakeElement(std::move(rootNode));
    return doc;
}

XmlDocument XmlDocument::Build(const XmlElement& root)
{
    XmlDocument doc;
    doc._root = root;
    return doc;
}

std::vector<uint8_t> XmlDocument::SaveToUtf8() const
{
    std::string out;
    out.reserve(4096);

    out += "<?xml version=\"1.0\" encoding=\"utf-8\"?>";

    if (!_root.IsNull()) {
        SerializeScope scope = SerializeScope::Root();
        int genCounter = 1;
        SerializeElementImpl(out, _root, scope, genCounter, nullptr);
    }

    return std::vector<uint8_t>(out.begin(), out.end());
}

}}  // namespace Aspose::Cells_FOSS
