// Инвентаризация — оконное приложение для Windows (Win32 API, без сторонних библиотек)
//
// Столбцы по умолчанию: Вещь | Количество | Местонахождение | Кому выдано.
// Меню «Таблица»: импорт/экспорт (CSV для Excel или текст с табуляцией), настройка столбцов,
//                 папка с данными, очистка таблицы.
// Меню «Вид»:     тема, акцентный цвет, размер шрифта, высота строк, чередование строк,
//                 показ панели ввода и строки состояния.
//
// Данные и настройки автоматически сохраняются в %APPDATA%\InventoryApp:
//   inventory.txt  — таблица (UTF-8, поля через табуляцию), inventory.txt.bak — копия на момент запуска
//   settings.ini   — настройки вида
//
// Сборка (MinGW):
//   windres app.rc -O coff -o app.res
//   g++ -std=c++17 -O2 -municode -mwindows main.cpp app.res -o inventory.exe -lcomctl32 -ldwmapi -luxtheme -lgdi32 -lcomdlg32 -lshell32

#ifndef UNICODE
#define UNICODE
#endif
#ifndef _UNICODE
#define _UNICODE
#endif
#define WINVER 0x0A00
#define _WIN32_WINNT 0x0A00

#include <windows.h>
#include <windowsx.h>
#include <commctrl.h>
#include <dwmapi.h>
#include <uxtheme.h>
#include <commdlg.h>
#include <shlobj.h>
#include <shellapi.h>

#include <algorithm>
#include <cstdio>
#include <cwctype>
#include <map>
#include <string>
#include <vector>

using std::wstring;

// ---------------------------------------------------------------------------
// Темы и цвета
// ---------------------------------------------------------------------------
struct Theme {
    const wchar_t* name;
    bool dark;
    COLORREF bg, surface, input, rowAlt, border, text, muted, hover, statusBg;
};

static const Theme kThemes[] = {
    {L"Тёмная",  true,  RGB(22, 22, 26),  RGB(30, 30, 35),  RGB(38, 38, 44),  RGB(35, 35, 41),
     RGB(52, 52, 60),  RGB(232, 232, 236), RGB(145, 145, 158), RGB(46, 46, 54),  RGB(18, 18, 21)},
    {L"Графит",  true,  RGB(32, 32, 32),  RGB(40, 40, 40),  RGB(50, 50, 50),  RGB(45, 45, 45),
     RGB(66, 66, 66),  RGB(230, 230, 230), RGB(155, 155, 155), RGB(58, 58, 58),  RGB(26, 26, 26)},
    {L"Полночь", true,  RGB(13, 17, 23),  RGB(22, 27, 34),  RGB(30, 36, 45),  RGB(26, 32, 40),
     RGB(45, 52, 62),  RGB(230, 237, 243), RGB(139, 148, 158), RGB(36, 43, 54),  RGB(9, 12, 17)},
    {L"Светлая", false, RGB(241, 243, 246), RGB(255, 255, 255), RGB(255, 255, 255), RGB(247, 248, 250),
     RGB(214, 218, 225), RGB(24, 24, 27),   RGB(102, 108, 120), RGB(232, 235, 240), RGB(233, 236, 241)},
};
static const int kThemeCount = sizeof kThemes / sizeof kThemes[0];

struct Accent {
    const wchar_t* name;
    COLORREF color;
};
static const Accent kAccents[] = {
    {L"Синий", RGB(59, 130, 246)},      {L"Фиолетовый", RGB(139, 92, 246)}, {L"Изумрудный", RGB(16, 170, 120)},
    {L"Бирюзовый", RGB(6, 160, 190)},   {L"Оранжевый", RGB(234, 108, 20)},  {L"Розовый", RGB(219, 62, 140)},
};
static const int kAccentCount = sizeof kAccents / sizeof kAccents[0];

static const wchar_t* kFontNames[] = {L"Мелкий", L"Обычный", L"Крупный"};
static const int kFontPx[] = {13, 15, 17};
static const wchar_t* kRowNames[] = {L"Компактная", L"Обычная", L"Просторная"};
static const int kRowPx[] = {26, 34, 44};

// Настройки вида (сохраняются в settings.ini)
struct ViewSettings {
    int theme = 0, accent = 0, font = 1, row = 1;
    bool stripes = true, showForm = true, showStatus = true;
};
static ViewSettings g_view;

// Текущие цвета — пересчитываются при смене темы
static COLORREF kBg, kSurface, kInput, kRowAlt, kBorder, kText, kMuted, kHover, kStatusBg;
static COLORREF kAccent, kSelected, kFocus, kIssued, kOk, kError, kDanger, kSuccess;

static COLORREF mix(COLORREF a, COLORREF b, int pctB) {
    auto m = [pctB](int x, int y) { return (BYTE)((x * (100 - pctB) + y * pctB) / 100); };
    return RGB(m(GetRValue(a), GetRValue(b)), m(GetGValue(a), GetGValue(b)), m(GetBValue(a), GetBValue(b)));
}

static void computeColors() {
    const Theme& t = kThemes[g_view.theme];
    kBg = t.bg; kSurface = t.surface; kInput = t.input; kRowAlt = t.rowAlt; kBorder = t.border;
    kText = t.text; kMuted = t.muted; kHover = t.hover; kStatusBg = t.statusBg;
    kAccent = kAccents[g_view.accent].color;
    kFocus = kAccent;
    kSelected = mix(t.surface, kAccent, t.dark ? 30 : 18);
    kIssued = t.dark ? RGB(245, 180, 70) : RGB(176, 105, 0);
    kOk = t.dark ? RGB(74, 222, 128) : RGB(22, 140, 70);
    kError = t.dark ? RGB(248, 113, 113) : RGB(200, 40, 40);
    kDanger = t.dark ? RGB(248, 113, 113) : RGB(200, 40, 40);
    kSuccess = t.dark ? RGB(74, 222, 128) : RGB(22, 140, 70);
}

// ---------------------------------------------------------------------------
// Идентификаторы
// ---------------------------------------------------------------------------
enum {
    IDC_LIST = 100,
    IDC_SEARCH,
    IDB_ADD = 200, IDB_EDIT, IDB_DELETE, IDB_ISSUE, IDB_RETURN, IDB_CLEAR,
    IDB_MENU_TABLE, IDB_MENU_VIEW,
    IDC_FIELD0 = 300,  // поля формы: IDC_FIELD0 + номер столбца
    // пункты меню столбцов: база + номер столбца
    IDM_ADDCOL = 1000,
    IDM_RENAME = 1100,
    IDM_DELETE = 1200,
    IDM_LEFT   = 1300,
    IDM_RIGHT  = 1400,
    // меню «Таблица»
    IDM_IMPORT = 2000, IDM_EXPORT, IDM_OPENFOLDER, IDM_CLEARALL,
    // меню «Вид»
    IDM_THEME0 = 2100, IDM_ACCENT0 = 2200, IDM_FONT0 = 2300, IDM_ROW0 = 2400,
    IDM_STRIPES = 2500, IDM_SHOWFORM, IDM_SHOWSTATUS, IDM_RESETVIEW,
};

static const int kMaxColumns = 16;

// ---------------------------------------------------------------------------
// Столбцы и данные
// ---------------------------------------------------------------------------
enum Kind { K_NAME = 0, K_QTY = 1, K_LOC = 2, K_WHO = 3, K_CUSTOM = 4 };

struct Column {
    int id;        // для встроенных совпадает с Kind, для своих — от 100 и выше
    Kind kind;
    wstring title;
};

struct Item {
    wstring name;
    int quantity = 0;
    wstring location;
    wstring issuedTo;               // пусто — на складе
    std::map<int, wstring> extra;   // значения своих столбцов: id столбца -> текст
    wstring desc;                   // описание записи (многострочное, \n — перевод строки)
};

static std::vector<Column> g_cols;  // в порядке отображения
static std::vector<Item> g_items;
static wstring g_dataPath, g_dataDir, g_settingsPath;
static int g_sortCol = -1;          // номер столбца в g_cols
static bool g_sortAsc = true;

static void defaultColumns() {
    g_cols = {{K_NAME, K_NAME, L"Вещь"},
              {K_QTY, K_QTY, L"Количество"},
              {K_LOC, K_LOC, L"Местонахождение"},
              {K_WHO, K_WHO, L"Кому выдано"}};
}

static int colIndexByKind(Kind k) {
    for (size_t i = 0; i < g_cols.size(); ++i)
        if (g_cols[i].kind == k) return (int)i;
    return -1;
}

static wstring colTitle(Kind k) {
    int i = colIndexByKind(k);
    return i >= 0 ? g_cols[i].title : L"";
}

static int nextCustomId() {
    int id = 100;
    for (const auto& c : g_cols) id = std::max(id, c.id + 1);
    return id;
}

static wstring getValue(const Item& it, const Column& c) {
    switch (c.kind) {
        case K_NAME: return it.name;
        case K_QTY: return std::to_wstring(it.quantity);
        case K_LOC: return it.location;
        case K_WHO: return it.issuedTo;
        default: {
            auto f = it.extra.find(c.id);
            return f == it.extra.end() ? L"" : f->second;
        }
    }
}

static void setValue(Item& it, const Column& c, const wstring& v) {
    switch (c.kind) {
        case K_NAME: it.name = v; break;
        case K_QTY: it.quantity = _wtoi(v.c_str()); break;
        case K_LOC: it.location = v; break;
        case K_WHO: it.issuedTo = v; break;
        default:
            if (v.empty()) it.extra.erase(c.id);
            else it.extra[c.id] = v;
    }
}

// ---------------------------------------------------------------------------
// Окна и ресурсы GDI
// ---------------------------------------------------------------------------
static HINSTANCE g_inst;
static HWND g_main, g_list, g_header, g_status, g_statusRight, g_search;
static std::vector<HWND> g_edits, g_labels;   // по одному на столбец (в порядке g_cols)
static std::vector<RECT> g_boxes;             // рамки полей формы
static RECT g_searchBox, g_formCard, g_tableCard, g_statusBar, g_brand, g_panelTitle, g_descBox;
static HWND g_desc, g_descLabel;
static bool g_filling = false;                // true, пока форма заполняется программно
static const int IDC_DESC = 290;
static const int kActionButtons = 6;          // Добавить … Очистить
static HWND g_buttons[kActionButtons];
static HWND g_menuTable, g_menuView;
static HWND g_openMenuButton = nullptr;       // кнопка меню, чьё меню сейчас открыто
static HFONT g_font, g_fontBold, g_fontLabel, g_fontTitle, g_fontIcon, g_fontIconSmall;
static HBRUSH g_brBg, g_brSurface, g_brInput, g_brStatus;
static HIMAGELIST g_rowImages;
static int g_dpi = 96;
static COLORREF g_statusColor;
static WNDPROC g_oldListProc, g_oldBtnProc;

static int S(int v) { return MulDiv(v, g_dpi, 96); }

// ---------------------------------------------------------------------------
// Утилиты
// ---------------------------------------------------------------------------
static wstring trim(const wstring& s) {
    size_t b = 0, e = s.size();
    while (b < e && std::iswspace(s[b])) ++b;
    while (e > b && std::iswspace(s[e - 1])) --e;
    return s.substr(b, e - b);
}

static wstring lower(wstring s) {
    if (!s.empty()) CharLowerBuffW(&s[0], (DWORD)s.size());
    return s;
}

static wstring clean(wstring s) {
    for (auto& c : s)
        if (c == L'\t' || c == L'\n' || c == L'\r') c = L' ';
    return trim(s);
}

static wstring getText(HWND h) {
    int n = GetWindowTextLengthW(h);
    wstring s(n, L'\0');
    if (n) GetWindowTextW(h, &s[0], n + 1);
    return clean(s);
}

static bool contains(const wstring& s, const wchar_t* part) { return s.find(part) != wstring::npos; }

static bool parseQty(wstring s, int& out) {
    s.erase(std::remove_if(s.begin(), s.end(), [](wchar_t c) { return std::iswspace(c) || c == 0xA0; }), s.end());
    if (s.empty() || s.size() > 9) return false;
    for (wchar_t c : s)
        if (c < L'0' || c > L'9') return false;
    out = _wtoi(s.c_str());
    return true;
}

static std::string toUtf8(const wstring& w) {
    if (w.empty()) return {};
    int n = WideCharToMultiByte(CP_UTF8, 0, w.c_str(), (int)w.size(), nullptr, 0, nullptr, nullptr);
    std::string s(n, '\0');
    WideCharToMultiByte(CP_UTF8, 0, w.c_str(), (int)w.size(), &s[0], n, nullptr, nullptr);
    return s;
}

static wstring fromUtf8(const std::string& s) {
    if (s.empty()) return {};
    int n = MultiByteToWideChar(CP_UTF8, 0, s.c_str(), (int)s.size(), nullptr, 0);
    wstring w(n, L'\0');
    MultiByteToWideChar(CP_UTF8, 0, s.c_str(), (int)s.size(), &w[0], n);
    return w;
}

static std::vector<std::string> splitTabs(const std::string& line) {
    std::vector<std::string> f;
    size_t s = 0;
    while (true) {
        size_t t = line.find('\t', s);
        f.push_back(line.substr(s, t == std::string::npos ? std::string::npos : t - s));
        if (t == std::string::npos) break;
        s = t + 1;
    }
    return f;
}

// ---------------------------------------------------------------------------
// Файлы
// ---------------------------------------------------------------------------
static bool fileExists(const wstring& p) { return GetFileAttributesW(p.c_str()) != INVALID_FILE_ATTRIBUTES; }

static bool writeFile(const wstring& path, const std::string& bytes) {
    FILE* f = _wfopen(path.c_str(), L"wb");
    if (!f) return false;
    bool ok = fwrite(bytes.data(), 1, bytes.size(), f) == bytes.size();
    ok = (fclose(f) == 0) && ok;
    return ok;
}

static bool readFile(const wstring& path, std::string& out) {
    FILE* f = _wfopen(path.c_str(), L"rb");
    if (!f) return false;
    char buf[8192];
    size_t n;
    out.clear();
    while ((n = fread(buf, 1, sizeof buf, f)) > 0) out.append(buf, n);
    fclose(f);
    return true;
}

// Описание хранится в одной строке файла: \\ -> \\\\, перевод строки -> \\n, табуляция -> \\t
static wstring escapeDesc(const wstring& d) {
    wstring o;
    for (wchar_t c : d) {
        if (c == L'\\') o += L"\\\\";
        else if (c == L'\n') o += L"\\n";
        else if (c == L'\t') o += L"\\t";
        else if (c != L'\r') o += c;
    }
    return o;
}

static wstring unescapeDesc(const wstring& d) {
    wstring o;
    for (size_t i = 0; i < d.size(); ++i) {
        if (d[i] == L'\\' && i + 1 < d.size()) {
            ++i;
            o += d[i] == L'n' ? L'\n' : d[i] == L't' ? L'\t' : d[i];
        } else {
            o += d[i];
        }
    }
    return o;
}

// Описание в поле ввода: переводы строк \r\n <-> \n
static wstring getDesc() {
    int n = GetWindowTextLengthW(g_desc);
    wstring s(n, L'\0');
    if (n) GetWindowTextW(g_desc, &s[0], n + 1);
    wstring o;
    for (wchar_t c : s)
        if (c != L'\r') o += c;
    while (!o.empty() && iswspace(o.back())) o.pop_back();
    return o;
}

static void setDesc(const wstring& d) {
    wstring o;
    for (wchar_t c : d) {
        if (c == L'\n') o += L"\r\n";
        else o += c;
    }
    g_filling = true;
    SetWindowTextW(g_desc, o.c_str());
    g_filling = false;
}

// Папка данных: %APPDATA%\InventoryApp. Старый файл рядом с exe переносится автоматически.
static void initDataPath() {
    wchar_t buf[MAX_PATH];
    GetModuleFileNameW(nullptr, buf, MAX_PATH);
    wstring exeDir = buf;
    exeDir = exeDir.substr(0, exeDir.find_last_of(L"\\/") + 1);

    wchar_t appdata[MAX_PATH];
    if (SUCCEEDED(SHGetFolderPathW(nullptr, CSIDL_APPDATA | CSIDL_FLAG_CREATE, nullptr, 0, appdata))) {
        wstring dir = wstring(appdata) + L"\\InventoryApp";
        CreateDirectoryW(dir.c_str(), nullptr);
        g_dataPath = dir + L"\\inventory.txt";
    } else {
        g_dataPath = exeDir + L"inventory.txt";
    }

    wstring old = exeDir + L"inventory.txt";
    if (!fileExists(g_dataPath) && fileExists(old) && old != g_dataPath)
        CopyFileW(old.c_str(), g_dataPath.c_str(), TRUE);

    if (fileExists(g_dataPath)) CopyFileW(g_dataPath.c_str(), (g_dataPath + L".bak").c_str(), FALSE);
}

// Формат файла:
//   #col<TAB>id<TAB>тип<TAB>название      — описание столбцов в порядке отображения
//   вещь<TAB>кол-во<TAB>место<TAB>кому<TAB>[свои столбцы в порядке их описания]
// Файлы старого формата (без строк #col) читаются как 4 стандартных столбца.
static void saveData() {
    std::string bytes;
    std::vector<int> custom;
    for (const auto& c : g_cols) {
        bytes += "#col\t" + std::to_string(c.id) + "\t" + std::to_string((int)c.kind) + "\t" + toUtf8(c.title) + "\n";
        if (c.kind == K_CUSTOM) custom.push_back(c.id);
    }
    for (const auto& it : g_items) {
        bytes += toUtf8(it.name) + "\t" + std::to_string(it.quantity) + "\t" + toUtf8(it.location) + "\t" +
                 toUtf8(it.issuedTo);
        for (int id : custom) {
            auto f = it.extra.find(id);
            bytes += "\t" + (f == it.extra.end() ? std::string() : toUtf8(f->second));
        }
        bytes += "\t" + toUtf8(escapeDesc(it.desc)) + "\n";
    }
    wstring tmp = g_dataPath + L".tmp";
    if (!writeFile(tmp, bytes) ||
        !MoveFileExW(tmp.c_str(), g_dataPath.c_str(), MOVEFILE_REPLACE_EXISTING | MOVEFILE_WRITE_THROUGH)) {
        wstring msg = L"Не удалось сохранить данные в файл:\n" + g_dataPath;
        MessageBoxW(g_main, msg.c_str(), L"Ошибка сохранения", MB_ICONERROR);
    }
}

static void loadData() {
    defaultColumns();
    std::string data;
    if (!readFile(g_dataPath, data)) return;
    if (data.size() >= 3 && (unsigned char)data[0] == 0xEF) data.erase(0, 3);  // BOM

    std::vector<Column> cols;
    std::vector<int> custom;
    size_t pos = 0;
    while (pos < data.size()) {
        size_t end = data.find('\n', pos);
        if (end == std::string::npos) end = data.size();
        std::string line = data.substr(pos, end - pos);
        pos = end + 1;
        if (!line.empty() && line.back() == '\r') line.pop_back();
        if (line.empty()) continue;

        auto fld = splitTabs(line);
        if (fld[0] == "#col") {
            if (fld.size() < 4) continue;
            Column c{atoi(fld[1].c_str()), (Kind)std::max(0, std::min(4, atoi(fld[2].c_str()))), fromUtf8(fld[3])};
            cols.push_back(c);
            if (c.kind == K_CUSTOM) custom.push_back(c.id);
            continue;
        }
        if (fld.size() < 3) continue;
        Item it;
        it.name = fromUtf8(fld[0]);
        it.quantity = atoi(fld[1].c_str());
        it.location = fromUtf8(fld[2]);
        if (fld.size() > 3) it.issuedTo = fromUtf8(fld[3]);
        for (size_t k = 0; k < custom.size() && 4 + k < fld.size(); ++k)
            if (!fld[4 + k].empty()) it.extra[custom[k]] = fromUtf8(fld[4 + k]);
        if (fld.size() > 4 + custom.size()) it.desc = unescapeDesc(fromUtf8(fld[4 + custom.size()]));
        g_items.push_back(it);
    }

    if (!cols.empty()) {
        // Если какой-то встроенный столбец потерялся — вернём его
        for (int k = K_NAME; k <= K_WHO; ++k) {
            bool found = false;
            for (const auto& c : cols) found = found || c.kind == k;
            if (!found) {
                std::vector<Column> def;
                std::swap(def, g_cols);
                defaultColumns();
                cols.push_back(g_cols[k]);
                std::swap(def, g_cols);
            }
        }
        g_cols = cols;
    }
}

// ---------------------------------------------------------------------------
// Строка состояния
// ---------------------------------------------------------------------------
static void setStatus(const wstring& msg, COLORREF color) {
    g_statusColor = color;
    SetWindowTextW(g_status, msg.c_str());
    InvalidateRect(g_status, nullptr, TRUE);
}

static void showSummary() {
    long long total = 0, issued = 0;
    for (const auto& it : g_items) {
        total += it.quantity;
        if (!it.issuedTo.empty()) issued += it.quantity;
    }
    wstring s = L"Записей: " + std::to_wstring(g_items.size()) + L"     Всего единиц: " +
                std::to_wstring(total) + L"     Выдано: " + std::to_wstring(issued) +
                L"     На складе: " + std::to_wstring(total - issued);
    setStatus(s, kMuted);
}

// ---------------------------------------------------------------------------
// Таблица
// ---------------------------------------------------------------------------
static int selectedIndex() {
    int row = ListView_GetNextItem(g_list, -1, LVNI_SELECTED);
    if (row < 0) return -1;
    LVITEMW lv{};
    lv.mask = LVIF_PARAM;
    lv.iItem = row;
    ListView_GetItem(g_list, &lv);
    return (int)lv.lParam;
}

static std::map<int, int> g_colW;  // ширины, заданные пользователем: id столбца -> пиксели при 96 dpi

static void fitColumns() {
    if (!g_list) return;
    RECT rc;
    GetClientRect(g_list, &rc);
    int w = rc.right - rc.left;
    // «Количество» — узкий, «Вещь» — пошире, остальные поровну
    int fixed = 0, weights = 0;
    for (const auto& c : g_cols) {
        if (c.kind == K_QTY) fixed += S(120);
        else weights += c.kind == K_NAME ? 14 : 10;
    }
    int rest = std::max(0, w - fixed), used = 0;
    bool useSaved = !g_colW.empty();
    if (useSaved) {  // сохранённые ширины не должны давать горизонтальную прокрутку
        int sum = 0;
        for (size_t i = 0; i + 1 < g_cols.size(); ++i) {
            auto f = g_colW.find(g_cols[i].id);
            sum += f != g_colW.end() ? S(f->second) : S(120);
        }
        if (sum > w - S(60)) useSaved = false;
    }
    for (size_t i = 0; i < g_cols.size(); ++i) {
        int cw;
        auto f = useSaved ? g_colW.find(g_cols[i].id) : g_colW.end();
        if (f != g_colW.end()) cw = std::max(S(40), S(f->second));
        else if (g_cols[i].kind == K_QTY) cw = S(120);
        else cw = weights ? rest * (g_cols[i].kind == K_NAME ? 14 : 10) / weights : S(100);
        if (i + 1 == g_cols.size()) cw = std::max(f != g_colW.end() ? cw : S(60), w - used);  // последний добирает остаток
        ListView_SetColumnWidth(g_list, (int)i, cw);
        used += cw;
    }
}

static void rebuildListColumns() {
    while (ListView_DeleteColumn(g_list, 0)) {}
    for (size_t i = 0; i < g_cols.size(); ++i) {
        LVCOLUMNW c{};
        c.mask = LVCF_TEXT | LVCF_WIDTH | LVCF_SUBITEM;
        c.pszText = const_cast<wchar_t*>(g_cols[i].title.c_str());
        c.cx = S(120);
        c.iSubItem = (int)i;
        ListView_InsertColumn(g_list, (int)i, &c);
    }
}

static wstring displayValue(const Item& it, const Column& c) {
    if (c.kind == K_WHO && it.issuedTo.empty()) return L"— на складе";
    return getValue(it, c);
}

static void refreshList(int selectItemIndex = -1) {
    wstring q = lower(getText(g_search));
    SendMessageW(g_list, WM_SETREDRAW, FALSE, 0);
    ListView_DeleteAllItems(g_list);
    int row = 0, selRow = -1;
    for (size_t i = 0; i < g_items.size(); ++i) {
        const Item& it = g_items[i];
        if (!q.empty()) {
            wstring all;
            for (const auto& c : g_cols) all += getValue(it, c) + L"\n";
            if (lower(all).find(q) == wstring::npos) continue;
        }
        wstring first = displayValue(it, g_cols[0]);
        LVITEMW lv{};
        lv.mask = LVIF_TEXT | LVIF_PARAM;
        lv.iItem = row;
        lv.pszText = const_cast<wchar_t*>(first.c_str());
        lv.lParam = (LPARAM)i;
        ListView_InsertItem(g_list, &lv);
        for (size_t c = 1; c < g_cols.size(); ++c) {
            wstring v = displayValue(it, g_cols[c]);
            ListView_SetItemText(g_list, row, (int)c, const_cast<wchar_t*>(v.c_str()));
        }
        if ((int)i == selectItemIndex) selRow = row;
        ++row;
    }
    if (selRow >= 0) {
        ListView_SetItemState(g_list, selRow, LVIS_SELECTED | LVIS_FOCUSED, LVIS_SELECTED | LVIS_FOCUSED);
        ListView_EnsureVisible(g_list, selRow, FALSE);
    }
    SendMessageW(g_list, WM_SETREDRAW, TRUE, 0);
    fitColumns();
    InvalidateRect(g_list, nullptr, TRUE);
}

// ---------------------------------------------------------------------------
// Форма
// ---------------------------------------------------------------------------
static HWND editFor(Kind k) {
    int i = colIndexByKind(k);
    return i >= 0 && i < (int)g_edits.size() ? g_edits[i] : nullptr;
}

static void refreshPanelTitle() {
    if (g_main) InvalidateRect(g_main, &g_panelTitle, FALSE);
}

static void clearForm() {
    for (HWND e : g_edits) SetWindowTextW(e, L"");
    setDesc(L"");
    int row = ListView_GetNextItem(g_list, -1, LVNI_SELECTED);
    if (row >= 0) ListView_SetItemState(g_list, row, 0, LVIS_SELECTED);
    if (!g_edits.empty()) SetFocus(g_edits[0]);
    refreshPanelTitle();
}

static void fillForm(int idx) {
    const Item& it = g_items[idx];
    setDesc(it.desc);
    refreshPanelTitle();
    for (size_t i = 0; i < g_cols.size() && i < g_edits.size(); ++i)
        SetWindowTextW(g_edits[i], getValue(it, g_cols[i]).c_str());
}

// Количество из поля. -1 — если поле пустое или некорректное
static int readQty() {
    int q;
    return parseQty(getText(editFor(K_QTY)), q) ? q : -1;
}

// Записать значения всех полей формы в запись (кроме количества — его проверяют отдельно)
static void formToItem(Item& it) {
    for (size_t i = 0; i < g_cols.size() && i < g_edits.size(); ++i)
        if (g_cols[i].kind != K_QTY) setValue(it, g_cols[i], getText(g_edits[i]));
    it.desc = getDesc();
}

// ---------------------------------------------------------------------------
// Действия с записями
// ---------------------------------------------------------------------------
static bool validateForm(int minQty) {
    if (getText(editFor(K_NAME)).empty()) {
        setStatus(L"Заполните поле «" + colTitle(K_NAME) + L"»", kError);
        SetFocus(editFor(K_NAME));
        return false;
    }
    if (readQty() < minQty) {
        setStatus(L"Поле «" + colTitle(K_QTY) + L"» должно быть числом не меньше " + std::to_wstring(minQty), kError);
        SetFocus(editFor(K_QTY));
        return false;
    }
    if (getText(editFor(K_LOC)).empty()) {
        setStatus(L"Заполните поле «" + colTitle(K_LOC) + L"»", kError);
        SetFocus(editFor(K_LOC));
        return false;
    }
    return true;
}

static void onAdd() {
    if (!validateForm(1)) return;
    Item it;
    formToItem(it);
    it.quantity = readQty();
    g_items.push_back(it);
    saveData();
    refreshList((int)g_items.size() - 1);
    clearForm();
    showSummary();
    setStatus(L"Добавлено: " + it.name, kOk);
}

static void onEdit() {
    int idx = selectedIndex();
    if (idx < 0) { setStatus(L"Выберите запись в таблице", kError); return; }
    if (!validateForm(0)) return;
    Item& it = g_items[idx];
    formToItem(it);
    it.quantity = readQty();
    saveData();
    refreshList(idx);
    showSummary();
    setStatus(L"Изменения сохранены", kOk);
}

static void onDelete() {
    int idx = selectedIndex();
    if (idx < 0) { setStatus(L"Выберите запись в таблице", kError); return; }
    wstring q = L"Удалить «" + g_items[idx].name + L"»?";
    if (MessageBoxW(g_main, q.c_str(), L"Удаление", MB_YESNO | MB_ICONQUESTION) != IDYES) return;
    g_items.erase(g_items.begin() + idx);
    saveData();
    refreshList();
    clearForm();
    showSummary();
    setStatus(L"Запись удалена", kOk);
}

// Выдать: берутся «Кому выдано» и «Количество» из формы. Можно выдать часть — запись разделится.
static void onIssue() {
    int idx = selectedIndex();
    if (idx < 0) { setStatus(L"Выберите вещь в таблице", kError); return; }
    if (!g_items[idx].issuedTo.empty()) {
        setStatus(L"Уже выдано: " + g_items[idx].issuedTo + L". Сначала оформите возврат", kError);
        return;
    }
    wstring who = getText(editFor(K_WHO));
    if (who.empty()) {
        setStatus(L"Впишите, кому выдать, в поле «" + colTitle(K_WHO) + L"»", kError);
        SetFocus(editFor(K_WHO));
        return;
    }
    int have = g_items[idx].quantity;
    int n = readQty();
    if (n < 0) n = have;
    if (n < 1 || n > have) {
        setStatus(L"Можно выдать от 1 до " + std::to_wstring(have) + L" шт.", kError);
        SetFocus(editFor(K_QTY));
        return;
    }
    int sel = idx;
    if (n == have) {
        g_items[idx].issuedTo = who;
    } else {
        Item part = g_items[idx];
        part.quantity = n;
        part.issuedTo = who;
        g_items[idx].quantity -= n;
        g_items.insert(g_items.begin() + idx + 1, part);
        sel = idx + 1;
    }
    saveData();
    refreshList(sel);
    showSummary();
    setStatus(L"Выдано " + std::to_wstring(n) + L" шт. — " + who, kOk);
}

static bool sameExceptQty(const Item& a, const Item& b) {
    return lower(a.name) == lower(b.name) && lower(a.location) == lower(b.location) && a.extra == b.extra;
}

// Вернуть: запись снова на складе (место можно поменять в поле), объединяется с такой же вещью
static void onReturn() {
    int idx = selectedIndex();
    if (idx < 0) { setStatus(L"Выберите вещь в таблице", kError); return; }
    if (g_items[idx].issuedTo.empty()) { setStatus(L"Эта вещь и так на складе", kError); return; }
    wstring loc = getText(editFor(K_LOC));
    if (!loc.empty()) g_items[idx].location = loc;
    wstring who = g_items[idx].issuedTo;
    g_items[idx].issuedTo.clear();

    int sel = idx;
    for (size_t j = 0; j < g_items.size(); ++j) {
        if ((int)j != idx && g_items[j].issuedTo.empty() && sameExceptQty(g_items[j], g_items[idx])) {
            g_items[j].quantity += g_items[idx].quantity;
            g_items.erase(g_items.begin() + idx);
            sel = (int)j > idx ? (int)j - 1 : (int)j;
            break;
        }
    }
    saveData();
    refreshList(sel);
    if (sel >= 0) fillForm(sel);
    showSummary();
    setStatus(L"Возврат от " + who + L" оформлен", kOk);
}

static void onSort(int col) {
    if (col < 0 || col >= (int)g_cols.size()) return;
    if (g_sortCol == col) g_sortAsc = !g_sortAsc;
    else { g_sortCol = col; g_sortAsc = true; }
    Column c = g_cols[col];
    std::stable_sort(g_items.begin(), g_items.end(), [&c](const Item& a, const Item& b) {
        int r;
        if (c.kind == K_QTY) r = a.quantity < b.quantity ? -1 : a.quantity > b.quantity;
        else r = lstrcmpiW(getValue(a, c).c_str(), getValue(b, c).c_str());
        return g_sortAsc ? r < 0 : r > 0;
    });
    saveData();
    refreshList();
    InvalidateRect(g_header, nullptr, TRUE);
}

// ---------------------------------------------------------------------------
// Отрисовка
// ---------------------------------------------------------------------------
static COLORREF shade(COLORREF c, int d) {
    auto f = [d](int v) { return (BYTE)std::max(0, std::min(255, v + d)); };
    return RGB(f(GetRValue(c)), f(GetGValue(c)), f(GetBValue(c)));
}

static void fillRound(HDC dc, const RECT& r, COLORREF fill, COLORREF border, int radius) {
    HBRUSH br = CreateSolidBrush(fill);
    HPEN pen = CreatePen(PS_SOLID, 1, border);
    HGDIOBJ ob = SelectObject(dc, br), op = SelectObject(dc, pen);
    RoundRect(dc, r.left, r.top, r.right, r.bottom, radius, radius);
    SelectObject(dc, ob);
    SelectObject(dc, op);
    DeleteObject(br);
    DeleteObject(pen);
}

static void fillRect(HDC dc, const RECT& r, COLORREF c) {
    HBRUSH b = CreateSolidBrush(c);
    FillRect(dc, &r, b);
    DeleteObject(b);
}

static void hline(HDC dc, int x1, int x2, int y, COLORREF c) {
    RECT r = {x1, y, x2, y + 1};
    fillRect(dc, r, c);
}

// Вид кнопки: основная (залитая акцентом), обычная (с рамкой), пункт меню (плоская)
enum BtnKind { BTN_PRIMARY, BTN_SECONDARY, BTN_MENU };

struct BtnStyle {
    BtnKind kind;
    const wchar_t* icon;  // символ шрифта Segoe MDL2 Assets
    COLORREF iconColor;
    COLORREF parentBg;
};

static BtnStyle buttonStyle(UINT id) {
    switch (id) {
        case IDB_ADD:    return {BTN_PRIMARY, L"\uE710", RGB(255, 255, 255), kSurface};
        case IDB_EDIT:   return {BTN_SECONDARY, L"\uE74E", kAccent, kSurface};
        case IDB_DELETE: return {BTN_SECONDARY, L"\uE74D", kDanger, kSurface};
        case IDB_ISSUE:  return {BTN_SECONDARY, L"\uE72A", kIssued, kSurface};
        case IDB_RETURN: return {BTN_SECONDARY, L"\uE7A7", kSuccess, kSurface};
        case IDB_CLEAR:  return {BTN_SECONDARY, L"\uE894", kMuted, kSurface};
        case IDB_MENU_TABLE:
        case IDB_MENU_VIEW: return {BTN_MENU, nullptr, kMuted, kBg};
        case IDOK:       return {BTN_PRIMARY, nullptr, RGB(255, 255, 255), kBg};
        default:         return {BTN_SECONDARY, nullptr, kMuted, kBg};
    }
}

static void drawButton(const DRAWITEMSTRUCT* d) {
    BtnStyle st = buttonStyle(d->CtlID);
    bool pressed = (d->itemState & ODS_SELECTED) || d->hwndItem == g_openMenuButton;
    bool hot = GetPropW(d->hwndItem, L"hot") != nullptr;
    bool focus = (d->itemState & ODS_FOCUS) && !(d->itemState & ODS_NOFOCUSRECT);
    HDC dc = d->hDC;
    RECT r = d->rcItem;

    fillRect(dc, r, st.parentBg);
    COLORREF textColor = kText;
    switch (st.kind) {
        case BTN_PRIMARY: {
            COLORREF c = pressed ? shade(kAccent, -24) : hot ? shade(kAccent, 18) : kAccent;
            fillRound(dc, r, c, focus ? shade(kAccent, 60) : c, S(10));
            textColor = RGB(255, 255, 255);
            break;
        }
        case BTN_SECONDARY: {
            COLORREF c = pressed ? shade(kHover, -8) : hot ? kHover : kInput;
            fillRound(dc, r, c, focus ? kFocus : kBorder, S(10));
            break;
        }
        case BTN_MENU: {
            if (pressed || hot) fillRound(dc, r, kHover, kHover, S(10));
            textColor = (pressed || hot) ? kText : kMuted;
            break;
        }
    }

    wchar_t text[64];
    GetWindowTextW(d->hwndItem, text, 64);
    SetBkMode(dc, TRANSPARENT);

    // Иконка + текст по центру (у меню — текст + стрелка)
    SIZE ts{}, is{};
    SelectObject(dc, g_fontBold);
    GetTextExtentPoint32W(dc, text, lstrlenW(text), &ts);
    const wchar_t* icon = st.icon;
    const wchar_t* chevron = st.kind == BTN_MENU ? L"\uE70D" : nullptr;
    int gap = S(8);
    if (icon) {
        SelectObject(dc, g_fontIcon);
        GetTextExtentPoint32W(dc, icon, 1, &is);
    } else if (chevron) {
        SelectObject(dc, g_fontIconSmall);
        GetTextExtentPoint32W(dc, chevron, 1, &is);
        gap = S(6);
    }
    int total = ts.cx + (is.cx ? is.cx + gap : 0);
    int x = r.left + (r.right - r.left - total) / 2;
    int cy = (r.top + r.bottom) / 2;

    if (icon) {
        SelectObject(dc, g_fontIcon);
        SetTextColor(dc, st.iconColor);
        TextOutW(dc, x, cy - is.cy / 2, icon, 1);
        x += is.cx + gap;
    }
    SelectObject(dc, g_fontBold);
    SetTextColor(dc, textColor);
    TextOutW(dc, x, cy - ts.cy / 2, text, lstrlenW(text));
    if (chevron) {
        x += ts.cx + gap;
        SelectObject(dc, g_fontIconSmall);
        SetTextColor(dc, kMuted);
        TextOutW(dc, x, cy - is.cy / 2 + S(1), chevron, 1);
    }
}

static void paintMain(HDC dc) {
    HWND focus = GetFocus();

    // Значок приложения
    fillRound(dc, g_brand, kAccent, kAccent, S(10));
    SelectObject(dc, g_fontIcon);
    SetBkMode(dc, TRANSPARENT);
    SetTextColor(dc, RGB(255, 255, 255));
    RECT br = g_brand;
    DrawTextW(dc, L"\uE7B8", 1, &br, DT_CENTER | DT_VCENTER | DT_SINGLELINE);

    // Заголовок приложения
    RECT tr = {g_brand.right + S(10), g_brand.top - S(4), g_brand.right + S(200), g_brand.bottom + S(4)};
    SelectObject(dc, g_fontTitle);
    SetTextColor(dc, kText);
    DrawTextW(dc, L"Инвентаризация", -1, &tr, DT_LEFT | DT_VCENTER | DT_SINGLELINE);

    // Поиск с иконкой-лупой
    fillRound(dc, g_searchBox, kInput, focus == g_search ? kFocus : kBorder, S(10));
    RECT ir = {g_searchBox.left + S(10), g_searchBox.top, g_searchBox.left + S(34), g_searchBox.bottom};
    SelectObject(dc, g_fontIcon);
    SetTextColor(dc, kMuted);
    DrawTextW(dc, L"\uE721", 1, &ir, DT_CENTER | DT_VCENTER | DT_SINGLELINE);

    // Карточка с формой
    if (g_view.showForm) {
        fillRound(dc, g_formCard, kSurface, kBorder, S(16));
        for (size_t i = 0; i < g_boxes.size() && i < g_edits.size(); ++i)
            fillRound(dc, g_boxes[i], kInput, focus == g_edits[i] ? kFocus : kBorder, S(10));
        fillRound(dc, g_descBox, kInput, focus == g_desc ? kFocus : kBorder, S(10));
        SelectObject(dc, g_fontBold);
        SetBkMode(dc, TRANSPARENT);
        SetTextColor(dc, kText);
        bool sel = ListView_GetNextItem(g_list, -1, LVNI_SELECTED) >= 0;
        RECT tr = g_panelTitle;
        DrawTextW(dc, sel ? L"Карточка записи" : L"Новая запись", -1, &tr, DT_LEFT | DT_VCENTER | DT_SINGLELINE);
    }

    // Карточка с таблицей
    fillRound(dc, g_tableCard, kSurface, kBorder, S(16));

    // Строка состояния
    if (g_view.showStatus) {
        fillRect(dc, g_statusBar, kStatusBg);
        hline(dc, g_statusBar.left, g_statusBar.right, g_statusBar.top, kBorder);
    }
}

static LRESULT listCustomDraw(LPNMLVCUSTOMDRAW cd) {
    switch (cd->nmcd.dwDrawStage) {
        case CDDS_PREPAINT:
            return CDRF_NOTIFYITEMDRAW;
        case CDDS_ITEMPREPAINT:
            return CDRF_NOTIFYSUBITEMDRAW;
        case CDDS_ITEMPREPAINT | CDDS_SUBITEM: {
            int row = (int)cd->nmcd.dwItemSpec;
            bool sel = ListView_GetItemState(g_list, row, LVIS_SELECTED) & LVIS_SELECTED;
            cd->nmcd.uItemState &= ~(CDIS_SELECTED | CDIS_FOCUS);
            cd->clrTextBk = sel ? kSelected : (g_view.stripes && row % 2 ? kRowAlt : kSurface);
            cd->clrText = kText;
            size_t idx = (size_t)cd->nmcd.lItemlParam;
            int sub = cd->iSubItem;
            if (sub >= 0 && sub < (int)g_cols.size() && idx < g_items.size()) {
                Kind k = g_cols[sub].kind;
                if (k == K_WHO) cd->clrText = g_items[idx].issuedTo.empty() ? kMuted : kIssued;
                SelectObject(cd->nmcd.hdc, k == K_NAME ? g_fontBold : g_font);
            }
            return CDRF_NEWFONT;
        }
    }
    return CDRF_DODEFAULT;
}

static LRESULT headerCustomDraw(LPNMCUSTOMDRAW cd) {
    if (cd->dwDrawStage == CDDS_PREPAINT) {
        fillRect(cd->hdc, cd->rc, kSurface);
        hline(cd->hdc, cd->rc.left, cd->rc.right, cd->rc.bottom - 1, kBorder);
        return CDRF_NOTIFYITEMDRAW;
    }
    if (cd->dwDrawStage == CDDS_ITEMPREPAINT) {
        RECT r = cd->rc;
        fillRect(cd->hdc, r, kSurface);
        hline(cd->hdc, r.left, r.right, r.bottom - 1, kBorder);

        int i = (int)cd->dwItemSpec;
        wstring t = i < (int)g_cols.size() ? g_cols[i].title : L"";
        CharUpperBuffW(&t[0], (DWORD)t.size());

        SetBkMode(cd->hdc, TRANSPARENT);
        SetTextColor(cd->hdc, i == g_sortCol ? kText : kMuted);
        SelectObject(cd->hdc, g_fontLabel);
        r.left += S(10);
        r.right -= S(22);
        DrawTextW(cd->hdc, t.c_str(), -1, &r, DT_LEFT | DT_VCENTER | DT_SINGLELINE | DT_END_ELLIPSIS);
        {   // разделитель столбцов — за него можно тянуть
            RECT d = {cd->rc.right - 1, cd->rc.top + S(7), cd->rc.right, cd->rc.bottom - S(7)};
            fillRect(cd->hdc, d, mix(kSurface, kMuted, 55));
        }
        if (i == g_sortCol) {
            SIZE sz;
            GetTextExtentPoint32W(cd->hdc, t.c_str(), (int)t.size(), &sz);
            RECT ar = {std::min<LONG>(r.left + sz.cx + S(6), r.right), cd->rc.top, cd->rc.right, cd->rc.bottom};
            SelectObject(cd->hdc, g_fontIconSmall);
            SetTextColor(cd->hdc, kAccent);
            DrawTextW(cd->hdc, g_sortAsc ? L"\uE70E" : L"\uE70D", 1, &ar, DT_LEFT | DT_VCENTER | DT_SINGLELINE);
        }
        return CDRF_SKIPDEFAULT;
    }
    return CDRF_DODEFAULT;
}

// Надпись по центру пустой таблицы
static void paintEmptyState(HWND h) {
    if (ListView_GetItemCount(h) > 0) return;
    RECT rc, hr;
    GetClientRect(h, &rc);
    GetWindowRect(g_header, &hr);
    rc.top += hr.bottom - hr.top;
    HDC dc = GetDC(h);
    SetBkMode(dc, TRANSPARENT);
    bool searching = GetWindowTextLengthW(g_search) > 0;

    RECT ir = rc;
    ir.bottom = (rc.top + rc.bottom) / 2;
    SelectObject(dc, g_fontTitle);
    SetTextColor(dc, kBorder);
    HFONT big = CreateFontW(-S(40), 0, 0, 0, FW_NORMAL, 0, 0, 0, DEFAULT_CHARSET, 0, 0, CLEARTYPE_QUALITY, 0,
                            L"Segoe MDL2 Assets");
    HGDIOBJ of = SelectObject(dc, big);
    DrawTextW(dc, searching ? L"\uE721" : L"\uE7B8", 1, &ir, DT_CENTER | DT_BOTTOM | DT_SINGLELINE);
    SelectObject(dc, of);
    DeleteObject(big);

    RECT t1 = rc;
    t1.top = ir.bottom + S(14);
    t1.bottom = t1.top + S(26);
    SelectObject(dc, g_fontBold);
    SetTextColor(dc, kText);
    DrawTextW(dc, searching ? L"Ничего не найдено" : L"Таблица пока пуста", -1, &t1,
              DT_CENTER | DT_TOP | DT_SINGLELINE);
    RECT t2 = t1;
    t2.top = t1.bottom;
    t2.bottom = t2.top + S(24);
    SelectObject(dc, g_font);
    SetTextColor(dc, kMuted);
    DrawTextW(dc,
              searching ? L"Попробуйте изменить запрос в поиске"
                        : L"Заполните карточку справа и нажмите «Добавить» — или импортируйте таблицу через меню «Таблица»",
              -1, &t2, DT_CENTER | DT_TOP | DT_SINGLELINE | DT_END_ELLIPSIS);
    ReleaseDC(h, dc);
}

// ---------------------------------------------------------------------------
// Кнопки (подсветка при наведении)
// ---------------------------------------------------------------------------
static LRESULT CALLBACK buttonProc(HWND h, UINT m, WPARAM w, LPARAM l) {
    switch (m) {
        case WM_MOUSEMOVE:
            if (!GetPropW(h, L"hot")) {
                SetPropW(h, L"hot", (HANDLE)1);
                TRACKMOUSEEVENT t{sizeof t, TME_LEAVE, h, 0};
                TrackMouseEvent(&t);
                InvalidateRect(h, nullptr, FALSE);
            }
            break;
        case WM_MOUSELEAVE:
            RemovePropW(h, L"hot");
            InvalidateRect(h, nullptr, FALSE);
            break;
        case WM_LBUTTONDBLCLK:  // быстрые повторные клики считаются обычными
            m = WM_LBUTTONDOWN;
            break;
        case WM_SETCURSOR:
            SetCursor(LoadCursor(nullptr, IDC_HAND));
            return TRUE;
        case WM_NCDESTROY:
            RemovePropW(h, L"hot");
            break;
    }
    return CallWindowProcW(g_oldBtnProc, h, m, w, l);
}

static HWND makeButton(HWND parent, int id, const wchar_t* text) {
    HWND h = CreateWindowExW(0, L"BUTTON", text, WS_CHILD | WS_VISIBLE | WS_TABSTOP | BS_OWNERDRAW,
                             0, 0, 0, 0, parent, (HMENU)(INT_PTR)id, g_inst, nullptr);
    WNDPROC old = (WNDPROC)SetWindowLongPtrW(h, GWLP_WNDPROC, (LONG_PTR)buttonProc);
    if (!g_oldBtnProc) g_oldBtnProc = old;
    return h;
}

static HWND makeLabel(HWND parent, const wchar_t* text, HFONT font) {
    HWND h = CreateWindowExW(0, L"STATIC", text, WS_CHILD | WS_VISIBLE | SS_LEFT | SS_NOPREFIX | SS_ENDELLIPSIS,
                             0, 0, 0, 0, parent, nullptr, g_inst, nullptr);
    SendMessageW(h, WM_SETFONT, (WPARAM)font, TRUE);
    return h;
}

static HWND makeEdit(HWND parent, int id, DWORD extra = 0) {
    HWND h = CreateWindowExW(0, L"EDIT", L"", WS_CHILD | WS_VISIBLE | WS_TABSTOP | ES_AUTOHSCROLL | extra,
                             0, 0, 0, 0, parent, (HMENU)(INT_PTR)id, g_inst, nullptr);
    SendMessageW(h, WM_SETFONT, (WPARAM)g_font, TRUE);
    SendMessageW(h, EM_SETLIMITTEXT, 200, 0);
    return h;
}

static void applyWindowTheme(HWND hwnd) {
    BOOL dark = kThemes[g_view.theme].dark;
    DwmSetWindowAttribute(hwnd, 20 /* DWMWA_USE_IMMERSIVE_DARK_MODE */, &dark, sizeof dark);
    DwmSetWindowAttribute(hwnd, 19 /* то же для старых сборок Windows 10 */, &dark, sizeof dark);
    // Windows 11: цвет заголовка окна и рамки под тему
    COLORREF cap = kBg, border = kBorder;
    DwmSetWindowAttribute(hwnd, 35 /* DWMWA_CAPTION_COLOR */, &cap, sizeof cap);
    DwmSetWindowAttribute(hwnd, 34 /* DWMWA_BORDER_COLOR */, &border, sizeof border);
    COLORREF txt = kText;
    DwmSetWindowAttribute(hwnd, 36 /* DWMWA_TEXT_COLOR */, &txt, sizeof txt);
}

// ---------------------------------------------------------------------------
// Окно ввода текста (для названий столбцов) — в цветах текущей темы
// ---------------------------------------------------------------------------
struct Prompt {
    HWND wnd = nullptr, edit = nullptr;
    RECT box{};
    wstring label, value;
    bool ok = false, done = false;
};
static Prompt* g_prompt = nullptr;

static LRESULT CALLBACK promptProc(HWND h, UINT m, WPARAM w, LPARAM l) {
    Prompt* p = g_prompt;
    switch (m) {
        case WM_CREATE: {
            applyWindowTheme(h);
            RECT rc;
            GetClientRect(h, &rc);
            int W = rc.right, pad = S(20);
            HWND lbl = makeLabel(h, p->label.c_str(), g_fontLabel);
            MoveWindow(lbl, pad, pad, W - 2 * pad, S(20), TRUE);
            p->box = {pad, pad + S(26), W - pad, pad + S(26) + S(40)};
            p->edit = makeEdit(h, 100);
            SendMessageW(p->edit, EM_SETLIMITTEXT, 60, 0);
            int eh = S(kFontPx[g_view.font] + 7);
            MoveWindow(p->edit, p->box.left + S(12), p->box.top + (S(40) - eh) / 2, W - 2 * pad - S(24), eh, TRUE);
            SetWindowTextW(p->edit, p->value.c_str());
            SendMessageW(p->edit, EM_SETSEL, 0, -1);
            int bw = S(110), bh = S(38), by = p->box.bottom + S(20);
            MoveWindow(makeButton(h, IDCANCEL, L"Отмена"), W - pad - bw, by, bw, bh, TRUE);
            MoveWindow(makeButton(h, IDOK, L"Готово"), W - pad - 2 * bw - S(10), by, bw, bh, TRUE);
            SetFocus(p->edit);
            return 0;
        }
        case WM_ERASEBKGND: {
            RECT rc;
            GetClientRect(h, &rc);
            FillRect((HDC)w, &rc, g_brBg);
            return 1;
        }
        case WM_PAINT: {
            PAINTSTRUCT ps;
            HDC dc = BeginPaint(h, &ps);
            fillRound(dc, p->box, kInput, kFocus, S(10));
            EndPaint(h, &ps);
            return 0;
        }
        case WM_CTLCOLORSTATIC:
            SetBkColor((HDC)w, kBg);
            SetTextColor((HDC)w, kMuted);
            return (LRESULT)g_brBg;
        case WM_CTLCOLOREDIT:
            SetBkColor((HDC)w, kInput);
            SetTextColor((HDC)w, kText);
            return (LRESULT)g_brInput;
        case WM_DRAWITEM:
            drawButton((const DRAWITEMSTRUCT*)l);
            return TRUE;
        case WM_COMMAND:
            if (LOWORD(w) == IDOK) {
                p->value = getText(p->edit);
                if (p->value.empty()) { MessageBeep(MB_ICONWARNING); return 0; }
                p->ok = true;
                DestroyWindow(h);
            } else if (LOWORD(w) == IDCANCEL) {
                DestroyWindow(h);
            }
            return 0;
        case WM_CLOSE:
            DestroyWindow(h);
            return 0;
        case WM_DESTROY:
            p->done = true;
            return 0;
    }
    return DefWindowProcW(h, m, w, l);
}

static bool promptText(const wstring& title, const wstring& label, wstring& value) {
    static bool registered = false;
    if (!registered) {
        WNDCLASSEXW wc{};
        wc.cbSize = sizeof wc;
        wc.lpfnWndProc = promptProc;
        wc.hInstance = g_inst;
        wc.hCursor = LoadCursor(nullptr, IDC_ARROW);
        wc.lpszClassName = L"InventoryPrompt";
        RegisterClassExW(&wc);
        registered = true;
    }
    Prompt p;
    p.label = label;
    p.value = value;
    g_prompt = &p;

    RECT want = {0, 0, S(440), S(170)};
    DWORD style = WS_POPUP | WS_CAPTION | WS_SYSMENU;
    AdjustWindowRectEx(&want, style, FALSE, WS_EX_DLGMODALFRAME);
    int ww = want.right - want.left, wh = want.bottom - want.top;
    RECT mr;
    GetWindowRect(g_main, &mr);
    int x = mr.left + (mr.right - mr.left - ww) / 2, y = mr.top + (mr.bottom - mr.top - wh) / 3;

    EnableWindow(g_main, FALSE);
    p.wnd = CreateWindowExW(WS_EX_DLGMODALFRAME, L"InventoryPrompt", title.c_str(), style, x, y, ww, wh,
                            g_main, nullptr, g_inst, nullptr);
    ShowWindow(p.wnd, SW_SHOW);

    MSG msg;
    bool quit = false;
    while (!p.done) {
        if (!GetMessageW(&msg, nullptr, 0, 0)) { quit = true; break; }
        if (!IsDialogMessageW(p.wnd, &msg)) {
            TranslateMessage(&msg);
            DispatchMessageW(&msg);
        }
    }
    EnableWindow(g_main, TRUE);
    SetForegroundWindow(g_main);
    g_prompt = nullptr;
    if (quit) PostQuitMessage((int)msg.wParam);
    if (p.ok) value = p.value;
    return p.ok;
}

// ---------------------------------------------------------------------------
// Раскладка и пересборка формы
// ---------------------------------------------------------------------------
static void layout(int W, int H);

static void relayout() {
    RECT rc;
    GetClientRect(g_main, &rc);
    layout(rc.right, rc.bottom);
    InvalidateRect(g_main, nullptr, TRUE);
}

static const wchar_t* cueFor(Kind k) {
    switch (k) {
        case K_NAME: return L"Например, ноутбук Dell";
        case K_QTY: return L"1";
        case K_LOC: return L"Склад, кабинет…";
        case K_WHO: return L"Пусто — на складе";
        default: return L"";
    }
}

// Пересоздать поля формы и столбцы таблицы под текущий список g_cols
static void rebuildColumnsUi() {
    // сохраним то, что уже введено в форме, по id столбца
    std::map<int, wstring> typed;
    for (HWND e : g_edits) {
        typed[(int)(INT_PTR)GetPropW(e, L"colid") - 1] = getText(e);
        RemovePropW(e, L"colid");
        DestroyWindow(e);
    }
    for (HWND l : g_labels) DestroyWindow(l);
    g_edits.clear();
    g_labels.clear();

    HWND after = g_search;
    for (size_t i = 0; i < g_cols.size(); ++i) {
        wstring up = g_cols[i].title;
        CharUpperBuffW(&up[0], (DWORD)up.size());
        g_labels.push_back(makeLabel(g_main, up.c_str(), g_fontLabel));
        HWND e = makeEdit(g_main, IDC_FIELD0 + (int)i, g_cols[i].kind == K_QTY ? ES_NUMBER : 0);
        SetPropW(e, L"colid", (HANDLE)(INT_PTR)(g_cols[i].id + 1));
        SendMessageW(e, EM_SETCUEBANNER, TRUE, (LPARAM)cueFor(g_cols[i].kind));
        auto f = typed.find(g_cols[i].id);
        if (f != typed.end()) SetWindowTextW(e, f->second.c_str());
        // порядок перехода по Tab: поиск → поля формы → кнопки → таблица
        SetWindowPos(e, after, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE);
        after = e;
        g_edits.push_back(e);
    }
    SetWindowPos(g_descLabel, after, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE);
    SetWindowPos(g_desc, g_descLabel, 0, 0, 0, 0, SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE);

    g_sortCol = -1;
    rebuildListColumns();
    relayout();
    refreshList(selectedIndex());
}

// ---------------------------------------------------------------------------
// Управление столбцами
// ---------------------------------------------------------------------------
static void addColumn() {
    if ((int)g_cols.size() >= kMaxColumns) {
        setStatus(L"Можно создать не больше " + std::to_wstring(kMaxColumns) + L" столбцов", kError);
        return;
    }
    wstring name;
    if (!promptText(L"Новый столбец", L"НАЗВАНИЕ НОВОГО СТОЛБЦА", name)) return;
    for (const auto& c : g_cols)
        if (lower(c.title) == lower(name)) { setStatus(L"Столбец «" + name + L"» уже есть", kError); return; }
    g_cols.push_back({nextCustomId(), K_CUSTOM, name});
    saveData();
    rebuildColumnsUi();
    setStatus(L"Добавлен столбец «" + name + L"»", kOk);
}

static void renameColumn(int i) {
    if (i < 0 || i >= (int)g_cols.size()) return;
    wstring name = g_cols[i].title;
    if (!promptText(L"Переименовать столбец", L"НОВОЕ НАЗВАНИЕ СТОЛБЦА", name)) return;
    for (size_t j = 0; j < g_cols.size(); ++j)
        if ((int)j != i && lower(g_cols[j].title) == lower(name)) {
            setStatus(L"Столбец «" + name + L"» уже есть", kError);
            return;
        }
    wstring old = g_cols[i].title;
    g_cols[i].title = name;
    saveData();
    rebuildColumnsUi();
    setStatus(L"Столбец «" + old + L"» переименован в «" + name + L"»", kOk);
}

static void deleteColumn(int i) {
    if (i < 0 || i >= (int)g_cols.size()) return;
    if (g_cols[i].kind != K_CUSTOM) {
        setStatus(L"Встроенный столбец удалить нельзя — его можно только переименовать", kError);
        return;
    }
    wstring q = L"Удалить столбец «" + g_cols[i].title + L"» вместе со всеми его значениями?";
    if (MessageBoxW(g_main, q.c_str(), L"Удаление столбца", MB_YESNO | MB_ICONQUESTION) != IDYES) return;
    int id = g_cols[i].id;
    wstring title = g_cols[i].title;
    for (auto& it : g_items) it.extra.erase(id);
    g_cols.erase(g_cols.begin() + i);
    saveData();
    rebuildColumnsUi();
    setStatus(L"Столбец «" + title + L"» удалён", kOk);
}

static void moveColumn(int i, int dir) {
    int j = i + dir;
    if (i < 0 || j < 0 || i >= (int)g_cols.size() || j >= (int)g_cols.size()) return;
    std::swap(g_cols[i], g_cols[j]);
    saveData();
    rebuildColumnsUi();
}

// Пункты действий для одного столбца
static void appendColumnActions(HMENU m, int i) {
    bool custom = g_cols[i].kind == K_CUSTOM;
    AppendMenuW(m, MF_STRING, IDM_RENAME + i, L"Переименовать…");
    AppendMenuW(m, MF_STRING | (i > 0 ? 0 : MF_GRAYED), IDM_LEFT + i, L"Сдвинуть влево");
    AppendMenuW(m, MF_STRING | (i + 1 < (int)g_cols.size() ? 0 : MF_GRAYED), IDM_RIGHT + i, L"Сдвинуть вправо");
    AppendMenuW(m, MF_SEPARATOR, 0, nullptr);
    AppendMenuW(m, MF_STRING | (custom ? 0 : MF_GRAYED), IDM_DELETE + i,
                custom ? L"Удалить столбец" : L"Удалить (встроенный — нельзя)");
}

// Подменю «Столбцы» со списком всех столбцов
static HMENU makeColumnsSubmenu() {
    HMENU menu = CreatePopupMenu();
    AppendMenuW(menu, MF_STRING | ((int)g_cols.size() < kMaxColumns ? 0 : MF_GRAYED), IDM_ADDCOL,
                L"Добавить столбец…");
    AppendMenuW(menu, MF_SEPARATOR, 0, nullptr);
    for (size_t i = 0; i < g_cols.size(); ++i) {
        HMENU sub = CreatePopupMenu();
        appendColumnActions(sub, (int)i);
        AppendMenuW(menu, MF_POPUP, (UINT_PTR)sub, g_cols[i].title.c_str());
    }
    return menu;
}

// Выполнить команду из меню столбцов. true — команда распознана
static bool handleColumnCommand(int cmd) {
    if (cmd == IDM_ADDCOL) addColumn();
    else if (cmd >= IDM_RENAME && cmd < IDM_RENAME + kMaxColumns) renameColumn(cmd - IDM_RENAME);
    else if (cmd >= IDM_DELETE && cmd < IDM_DELETE + kMaxColumns) deleteColumn(cmd - IDM_DELETE);
    else if (cmd >= IDM_LEFT && cmd < IDM_LEFT + kMaxColumns) moveColumn(cmd - IDM_LEFT, -1);
    else if (cmd >= IDM_RIGHT && cmd < IDM_RIGHT + kMaxColumns) moveColumn(cmd - IDM_RIGHT, +1);
    else return false;
    return true;
}

// Меню по правому клику на заголовке таблицы
static void showColumnsMenu(POINT pt, int focusCol) {
    HMENU menu = CreatePopupMenu();
    if (focusCol >= 0 && focusCol < (int)g_cols.size()) {
        wstring head = L"Столбец «" + g_cols[focusCol].title + L"»";
        AppendMenuW(menu, MF_STRING | MF_GRAYED, 0, head.c_str());
        AppendMenuW(menu, MF_SEPARATOR, 0, nullptr);
        appendColumnActions(menu, focusCol);
        AppendMenuW(menu, MF_SEPARATOR, 0, nullptr);
        AppendMenuW(menu, MF_STRING | ((int)g_cols.size() < kMaxColumns ? 0 : MF_GRAYED), IDM_ADDCOL,
                    L"Добавить столбец…");
    } else {
        DestroyMenu(menu);
        menu = makeColumnsSubmenu();
    }
    int cmd = TrackPopupMenu(menu, TPM_RETURNCMD | TPM_RIGHTBUTTON, pt.x, pt.y, 0, g_main, nullptr);
    DestroyMenu(menu);
    handleColumnCommand(cmd);
}

static void saveSettings();

// Правый клик по самой таблице: меню зависит от того, попал ли курсор на строку
static void showRowMenu(POINT pt) {
    POINT cp = pt;
    ScreenToClient(g_list, &cp);
    int row = -1;
    if (pt.x == -1 && pt.y == -1) {  // меню вызвано с клавиатуры
        row = ListView_GetNextItem(g_list, -1, LVNI_SELECTED);
        RECT r{};
        if (row >= 0) ListView_GetItemRect(g_list, row, &r, LVIR_BOUNDS);
        POINT p{r.left + S(40), r.bottom};
        ClientToScreen(g_list, &p);
        pt = p;
    } else {
        LVHITTESTINFO hit{};
        hit.pt = cp;
        row = ListView_HitTest(g_list, &hit);
        if (row >= 0) {
            ListView_SetItemState(g_list, row, LVIS_SELECTED | LVIS_FOCUSED, LVIS_SELECTED | LVIS_FOCUSED);
        } else {
            int cur = ListView_GetNextItem(g_list, -1, LVNI_SELECTED);
            if (cur >= 0) ListView_SetItemState(g_list, cur, 0, LVIS_SELECTED);
        }
    }

    enum { CM_ADD = 1, CM_DELETE, CM_ISSUE, CM_RETURN };
    HMENU menu = CreatePopupMenu();
    if (row >= 0) {
        int idx = selectedIndex();
        bool issued = idx >= 0 && !g_items[idx].issuedTo.empty();
        AppendMenuW(menu, MF_STRING, CM_ISSUE, L"Выдать (кому — в поле формы)");
        AppendMenuW(menu, MF_STRING | (issued ? 0 : MF_GRAYED), CM_RETURN, L"Вернуть на склад");
        AppendMenuW(menu, MF_SEPARATOR, 0, nullptr);
        AppendMenuW(menu, MF_STRING, CM_DELETE, L"Удалить строку");
        AppendMenuW(menu, MF_SEPARATOR, 0, nullptr);
    }
    wstring addText = L"Добавить " + (g_cols.empty() ? wstring(L"запись") : lower(g_cols[0].title));
    AppendMenuW(menu, MF_STRING, CM_ADD, addText.c_str());
    int cmd = TrackPopupMenu(menu, TPM_RETURNCMD | TPM_RIGHTBUTTON, pt.x, pt.y, 0, g_main, nullptr);
    DestroyMenu(menu);
    switch (cmd) {
        case CM_ADD:
            if (!g_view.showForm) {
                g_view.showForm = true;
                saveSettings();
                relayout();
            }
            clearForm();  // снимает выделение и ставит курсор в первое поле
            setStatus(L"Заполните поля и нажмите «Добавить»", kMuted);
            break;
        case CM_DELETE: onDelete(); break;
        case CM_ISSUE:
            if (!g_view.showForm) { g_view.showForm = true; saveSettings(); relayout(); }
            onIssue();
            break;
        case CM_RETURN: onReturn(); break;
    }
}

// Вертикальные линии между столбцами по всей высоте таблицы
static void paintColumnLines(HWND h) {
    if (ListView_GetItemCount(h) == 0) return;  // в пустой таблице линий нет
    RECT cr, hr;
    GetClientRect(h, &cr);
    GetWindowRect(g_header, &hr);
    int top = hr.bottom - hr.top;
    HDC dc = GetDC(h);
    COLORREF c = mix(kSurface, kBorder, 75);
    int count = Header_GetItemCount(g_header);
    for (int i = 0; i < count; ++i) {
        RECT ir;
        if (!Header_GetItemRect(g_header, i, &ir)) continue;
        MapWindowPoints(g_header, h, (POINT*)&ir, 2);
        if (ir.right <= 0 || ir.right >= cr.right) continue;  // последняя линия у самого края не нужна
        RECT line = {ir.right - 1, top, ir.right, cr.bottom};
        fillRect(dc, line, c);
    }
    ReleaseDC(h, dc);
}

// Подкласс таблицы: свой заголовок, правый клик по нему, надпись для пустой таблицы
static LRESULT CALLBACK listProc(HWND h, UINT m, WPARAM w, LPARAM l) {
    if (m == WM_NOTIFY) {
        auto* nh = (LPNMHDR)l;
        if (nh->hwndFrom == g_header) {
            if (nh->code == NM_CUSTOMDRAW) return headerCustomDraw((LPNMCUSTOMDRAW)l);
            if (nh->code == HDN_ENDTRACKW || nh->code == HDN_ENDTRACKA) {
                for (size_t i = 0; i < g_cols.size(); ++i)
                    g_colW[g_cols[i].id] = MulDiv(ListView_GetColumnWidth(g_list, (int)i), 96, g_dpi);
                saveSettings();
                InvalidateRect(g_list, nullptr, TRUE);
            }
            if (nh->code == HDN_DIVIDERDBLCLICKW || nh->code == HDN_DIVIDERDBLCLICKA) {
                // двойной клик по границе — вернуть автоматическую ширину этого столбца
                int i = ((LPNMHEADERW)l)->iItem;
                if (i >= 0 && i < (int)g_cols.size()) { g_colW.erase(g_cols[i].id); fitColumns(); saveSettings(); }
                return TRUE;
            }
            if (nh->code == NM_RCLICK) {
                POINT pt;
                GetCursorPos(&pt);
                HDHITTESTINFO hit{};
                hit.pt = pt;
                ScreenToClient(g_header, &hit.pt);
                SendMessageW(g_header, HDM_HITTEST, 0, (LPARAM)&hit);
                showColumnsMenu(pt, hit.iItem);
                return TRUE;
            }
        }
    }
    if (m == WM_CONTEXTMENU && (HWND)w != g_header) {
        POINT pt{GET_X_LPARAM(l), GET_Y_LPARAM(l)};
        RECT hr;
        GetWindowRect(g_header, &hr);
        if (!(pt.x != -1 && PtInRect(&hr, pt))) {
            showRowMenu(pt);
            return 0;
        }
    }
    if (m == WM_PAINT) {
        LRESULT r = CallWindowProcW(g_oldListProc, h, m, w, l);
        paintColumnLines(h);
        paintEmptyState(h);
        return r;
    }
    if (m == WM_SIZE) InvalidateRect(h, nullptr, TRUE);
    return CallWindowProcW(g_oldListProc, h, m, w, l);
}

// ---------------------------------------------------------------------------
// Импорт и экспорт
// ---------------------------------------------------------------------------

// Файл может быть в UTF-8 (с BOM или без), UTF-16 или в кодировке Windows-1251 (старый Excel)
static wstring decodeText(const std::string& b) {
    if (b.size() >= 2 && (unsigned char)b[0] == 0xFF && (unsigned char)b[1] == 0xFE)
        return wstring((const wchar_t*)(b.data() + 2), (b.size() - 2) / 2);
    size_t off = (b.size() >= 3 && (unsigned char)b[0] == 0xEF && (unsigned char)b[1] == 0xBB &&
                  (unsigned char)b[2] == 0xBF) ? 3 : 0;
    const char* p = b.data() + off;
    int len = (int)(b.size() - off);
    if (len <= 0) return L"";
    int n = MultiByteToWideChar(CP_UTF8, MB_ERR_INVALID_CHARS, p, len, nullptr, 0);
    UINT cp = CP_UTF8;
    if (n == 0) {
        cp = 1251;
        n = MultiByteToWideChar(cp, 0, p, len, nullptr, 0);
    }
    wstring w(n, L'\0');
    MultiByteToWideChar(cp, cp == CP_UTF8 ? MB_ERR_INVALID_CHARS : 0, p, len, &w[0], n);
    return w;
}

// Разбор CSV/TSV: разделитель определяется по первой строке, поддерживаются кавычки
static std::vector<std::vector<wstring>> parseTable(const wstring& text) {
    wchar_t delim = L';';
    {
        size_t sc = 0, cm = 0, tb = 0;
        bool q = false;
        for (wchar_t c : text) {
            if (c == L'"') q = !q;
            else if (!q) {
                if (c == L'\n') break;
                if (c == L';') ++sc;
                else if (c == L',') ++cm;
                else if (c == L'\t') ++tb;
            }
        }
        if (tb > 0 && tb >= sc && tb >= cm) delim = L'\t';
        else if (cm > sc) delim = L',';
    }

    std::vector<std::vector<wstring>> rows;
    std::vector<wstring> row;
    wstring field;
    bool q = false;
    for (size_t i = 0; i < text.size(); ++i) {
        wchar_t c = text[i];
        if (q) {
            if (c == L'"') {
                if (i + 1 < text.size() && text[i + 1] == L'"') { field += L'"'; ++i; }
                else q = false;
            } else {
                field += c;
            }
        } else if (c == L'"' && field.empty()) {
            q = true;
        } else if (c == delim) {
            row.push_back(field);
            field.clear();
        } else if (c == L'\n') {
            row.push_back(field);
            field.clear();
            rows.push_back(row);
            row.clear();
        } else if (c != L'\r') {
            field += c;
        }
    }
    if (!field.empty() || !row.empty()) {
        row.push_back(field);
        rows.push_back(row);
    }
    return rows;
}

// Встроенный столбец по типичным названиям (для файлов с другими заголовками)
static int builtinByKeyword(const wstring& h) {
    if (contains(h, L"кому") || contains(h, L"выдан") || contains(h, L"issued")) return K_WHO;
    if (contains(h, L"кол") || contains(h, L"qty") || contains(h, L"quant")) return K_QTY;
    if (contains(h, L"мест") || contains(h, L"loc")) return K_LOC;
    if (contains(h, L"вещ") || contains(h, L"наимен") || contains(h, L"назв") || contains(h, L"name") ||
        contains(h, L"item"))
        return K_NAME;
    return -1;
}

static void onImport() {
    wchar_t file[MAX_PATH] = L"";
    OPENFILENAMEW of{};
    of.lStructSize = sizeof of;
    of.hwndOwner = g_main;
    of.lpstrFilter = L"Таблицы (*.csv; *.txt; *.tsv)\0*.csv;*.txt;*.tsv\0Все файлы (*.*)\0*.*\0";
    of.lpstrFile = file;
    of.nMaxFile = MAX_PATH;
    of.lpstrTitle = L"Импорт таблицы";
    of.Flags = OFN_FILEMUSTEXIST | OFN_PATHMUSTEXIST | OFN_NOCHANGEDIR | OFN_EXPLORER;
    if (!GetOpenFileNameW(&of)) return;

    std::string bytes;
    if (!readFile(file, bytes)) {
        MessageBoxW(g_main, L"Не удалось открыть файл", L"Импорт", MB_ICONERROR);
        return;
    }
    auto rows = parseTable(decodeText(bytes));
    if (rows.empty()) {
        MessageBoxW(g_main, L"Файл пустой", L"Импорт", MB_ICONWARNING);
        return;
    }

    // Есть ли строка заголовков: в ней нет чисел или встречаются известные названия столбцов
    bool header = true;
    {
        bool known = false, numeric = false;
        int dummy;
        for (const auto& cell : rows[0]) {
            wstring h = lower(trim(cell));
            if (parseQty(cell, dummy)) numeric = true;
            if (builtinByKeyword(h) >= 0) known = true;
            for (const auto& c : g_cols) known = known || lower(c.title) == h;
        }
        header = known || !numeric;
    }

    // Сопоставление: столбец файла -> номер столбца в g_cols (-1 — пропустить)
    std::vector<int> map;
    std::vector<Column> newCols = g_cols;
    size_t start = 0;
    if (header) {
        start = 1;
        std::vector<size_t> unknown;
        std::vector<bool> used(newCols.size(), false);
        for (size_t j = 0; j < rows[0].size(); ++j) {
            wstring h = lower(trim(rows[0][j]));
            int found = -1;
            for (size_t c = 0; c < newCols.size(); ++c)
                if (!used[c] && lower(newCols[c].title) == h) { found = (int)c; break; }
            if (found < 0) {
                int k = builtinByKeyword(h);
                for (size_t c = 0; c < newCols.size() && k >= 0; ++c)
                    if (!used[c] && newCols[c].kind == k) { found = (int)c; break; }
            }
            if (found >= 0) used[found] = true;
            else if (!h.empty()) unknown.push_back(j);
            map.push_back(found);
        }
        if (!unknown.empty()) {
            wstring list;
            for (size_t j : unknown) list += L"\n  • " + clean(rows[0][j]);
            wstring q = L"В файле есть столбцы, которых нет в таблице:" + list + L"\n\nДобавить их как новые столбцы?";
            if (MessageBoxW(g_main, q.c_str(), L"Импорт", MB_YESNO | MB_ICONQUESTION) == IDYES) {
                int id = nextCustomId();
                for (size_t j : unknown) {
                    if ((int)newCols.size() >= kMaxColumns) break;
                    newCols.push_back({id++, K_CUSTOM, clean(rows[0][j])});
                    map[j] = (int)newCols.size() - 1;
                }
            }
        }
    } else {
        for (size_t j = 0; j < rows[0].size(); ++j) map.push_back(j < newCols.size() ? (int)j : -1);
    }

    std::vector<Item> imported;
    int skipped = 0;
    for (size_t r = start; r < rows.size(); ++r) {
        const auto& row = rows[r];
        bool blank = true;
        for (const auto& f : row) if (!trim(f).empty()) { blank = false; break; }
        if (blank) continue;
        Item it;
        it.quantity = 1;  // если в файле нет количества
        bool bad = false;
        for (size_t j = 0; j < row.size() && j < map.size(); ++j) {
            if (map[j] < 0) continue;
            const Column& c = newCols[map[j]];
            wstring v = clean(row[j]);
            if (c.kind == K_QTY) {
                if (!parseQty(v, it.quantity)) bad = true;
            } else {
                if (c.kind == K_WHO && (v == L"—" || v == L"-" || v == L"— на складе")) v.clear();
                setValue(it, c, v);
            }
        }
        if (bad || it.name.empty()) { ++skipped; continue; }
        imported.push_back(it);
    }

    if (imported.empty()) {
        MessageBoxW(g_main, L"В файле не найдено ни одной записи с заполненными названием и количеством.",
                    L"Импорт", MB_ICONWARNING);
        return;
    }

    bool append = false;
    if (!g_items.empty()) {
        wstring q = L"Найдено записей: " + std::to_wstring(imported.size()) +
                    L".\n\nДа — добавить к текущей таблице\nНет — заменить текущую таблицу\nОтмена — ничего не делать";
        int ans = MessageBoxW(g_main, q.c_str(), L"Импорт", MB_YESNOCANCEL | MB_ICONQUESTION);
        if (ans == IDCANCEL) return;
        append = ans == IDYES;
    }
    bool colsChanged = newCols.size() != g_cols.size();
    g_cols = newCols;
    if (!append) g_items.clear();
    g_items.insert(g_items.end(), imported.begin(), imported.end());
    saveData();
    SetWindowTextW(g_search, L"");
    if (colsChanged) rebuildColumnsUi();
    refreshList();
    clearForm();
    showSummary();
    wstring msg = L"Импортировано записей: " + std::to_wstring(imported.size());
    if (skipped) msg += L" (пропущено строк с ошибками: " + std::to_wstring(skipped) + L")";
    setStatus(msg, kOk);
}

static wstring csvField(const wstring& s, wchar_t delim) {
    if (s.find_first_of(wstring(L"\"\r\n") + delim) == wstring::npos) return s;
    wstring r = L"\"";
    for (wchar_t c : s) r += (c == L'"') ? wstring(L"\"\"") : wstring(1, c);
    return r + L"\"";
}

static void onExport() {
    SYSTEMTIME st;
    GetLocalTime(&st);
    wchar_t file[MAX_PATH];
    swprintf(file, MAX_PATH, L"Инвентаризация_%04d-%02d-%02d", st.wYear, st.wMonth, st.wDay);

    OPENFILENAMEW of{};
    of.lStructSize = sizeof of;
    of.hwndOwner = g_main;
    of.lpstrFilter = L"CSV для Excel (*.csv)\0*.csv\0Текст с табуляцией (*.txt)\0*.txt\0";
    of.lpstrFile = file;
    of.nMaxFile = MAX_PATH;
    of.lpstrDefExt = L"csv";
    of.lpstrTitle = L"Экспорт таблицы";
    of.Flags = OFN_OVERWRITEPROMPT | OFN_PATHMUSTEXIST | OFN_NOCHANGEDIR | OFN_EXPLORER;
    if (!GetSaveFileNameW(&of)) return;

    wchar_t d = of.nFilterIndex == 2 ? L'\t' : L';';
    wstring out;
    for (size_t c = 0; c < g_cols.size(); ++c) out += (c ? wstring(1, d) : L"") + csvField(g_cols[c].title, d);
    out += L"\r\n";
    for (const auto& it : g_items) {
        for (size_t c = 0; c < g_cols.size(); ++c) out += (c ? wstring(1, d) : L"") + csvField(getValue(it, g_cols[c]), d);
        out += L"\r\n";
    }
    std::string bytes = "\xEF\xBB\xBF" + toUtf8(out);  // BOM — чтобы Excel понял UTF-8
    if (!writeFile(file, bytes)) {
        MessageBoxW(g_main, L"Не удалось записать файл", L"Экспорт", MB_ICONERROR);
        return;
    }
    setStatus(L"Экспортировано записей: " + std::to_wstring(g_items.size()) + L" → " + file, kOk);
}

// ---------------------------------------------------------------------------
// Настройки вида: загрузка/сохранение, шрифты, тема
// ---------------------------------------------------------------------------
static void loadSettings() {
    const wchar_t* f = g_settingsPath.c_str();
    auto get = [f](const wchar_t* key, int def, int lo, int hi) {
        int v = (int)GetPrivateProfileIntW(L"view", key, def, f);
        return v < lo || v > hi ? def : v;
    };
    ViewSettings d;
    g_view.theme = get(L"theme", d.theme, 0, kThemeCount - 1);
    g_view.accent = get(L"accent", d.accent, 0, kAccentCount - 1);
    g_view.font = get(L"font", d.font, 0, 2);
    g_view.row = get(L"row", d.row, 0, 2);
    g_view.stripes = get(L"stripes", d.stripes, 0, 1) != 0;
    g_view.showForm = get(L"form", d.showForm, 0, 1) != 0;
    g_view.showStatus = get(L"status", d.showStatus, 0, 1) != 0;
    g_colW.clear();
    for (int id = 0; id < 200; ++id) {
        int v = (int)GetPrivateProfileIntW(L"widths", std::to_wstring(id).c_str(), 0, f);
        if (v >= 40 && v <= 2000) g_colW[id] = v;
    }
}

static void saveSettings() {
    const wchar_t* f = g_settingsPath.c_str();
    auto put = [f](const wchar_t* key, int v) {
        WritePrivateProfileStringW(L"view", key, std::to_wstring(v).c_str(), f);
    };
    put(L"theme", g_view.theme);
    put(L"accent", g_view.accent);
    put(L"font", g_view.font);
    put(L"row", g_view.row);
    put(L"stripes", g_view.stripes);
    put(L"form", g_view.showForm);
    put(L"status", g_view.showStatus);
    for (const auto& kv : g_colW)
        WritePrivateProfileStringW(L"widths", std::to_wstring(kv.first).c_str(), std::to_wstring(kv.second).c_str(), f);
}

static HFONT makeFont(int px, int weight, const wchar_t* face = L"Segoe UI") {
    return CreateFontW(-S(px), 0, 0, 0, weight, 0, 0, 0, DEFAULT_CHARSET, 0, 0, CLEARTYPE_QUALITY, 0, face);
}

static void applyFonts() {
    HFONT old[] = {g_font, g_fontBold, g_fontLabel, g_fontTitle, g_fontIcon, g_fontIconSmall};
    int px = kFontPx[g_view.font];
    g_font = makeFont(px, FW_NORMAL);
    g_fontBold = makeFont(px - 1, FW_SEMIBOLD);
    g_fontLabel = makeFont(px - 3, FW_SEMIBOLD);
    g_fontTitle = makeFont(px + 3, FW_SEMIBOLD);
    g_fontIcon = makeFont(px, FW_NORMAL, L"Segoe MDL2 Assets");
    g_fontIconSmall = makeFont(px - 5, FW_NORMAL, L"Segoe MDL2 Assets");

    if (g_list) {
        SendMessageW(g_search, WM_SETFONT, (WPARAM)g_font, FALSE);
        for (HWND e : g_edits) SendMessageW(e, WM_SETFONT, (WPARAM)g_font, FALSE);
        for (HWND lb : g_labels) SendMessageW(lb, WM_SETFONT, (WPARAM)g_fontLabel, FALSE);
        SendMessageW(g_desc, WM_SETFONT, (WPARAM)g_font, FALSE);
        SendMessageW(g_descLabel, WM_SETFONT, (WPARAM)g_fontLabel, FALSE);
        SendMessageW(g_status, WM_SETFONT, (WPARAM)g_font, FALSE);
        SendMessageW(g_statusRight, WM_SETFONT, (WPARAM)g_font, FALSE);
        SendMessageW(g_list, WM_SETFONT, (WPARAM)g_font, FALSE);
    }
    for (HFONT f : old)
        if (f) DeleteObject(f);
}

// Высота строк таблицы задаётся через «пустой» список картинок
static void applyRowHeight() {
    HIMAGELIST il = ImageList_Create(1, S(kRowPx[g_view.row]), ILC_COLOR32, 1, 1);
    ListView_SetImageList(g_list, il, LVSIL_SMALL);
    if (g_rowImages) ImageList_Destroy(g_rowImages);
    g_rowImages = il;
    SendMessageW(g_list, WM_SETFONT, (WPARAM)g_font, TRUE);  // заставляет таблицу пересчитать высоту строк
}

// Недокументированные функции uxtheme (Windows 10 1809+): тёмные меню и полосы прокрутки
static void applyUxThemeMode(bool dark) {
    static HMODULE ux = LoadLibraryExW(L"uxtheme.dll", nullptr, LOAD_LIBRARY_SEARCH_SYSTEM32);
    if (!ux) return;
    using SetAppMode = int(WINAPI*)(int);
    using AllowForWindow = bool(WINAPI*)(HWND, bool);
    using Flush = void(WINAPI*)();
    auto setMode = (SetAppMode)(void*)GetProcAddress(ux, MAKEINTRESOURCEA(135));
    auto allow = (AllowForWindow)(void*)GetProcAddress(ux, MAKEINTRESOURCEA(133));
    auto flush = (Flush)(void*)GetProcAddress(ux, MAKEINTRESOURCEA(136));
    if (setMode) setMode(dark ? 2 /* ForceDark */ : 3 /* ForceLight */);
    if (allow) { allow(g_list, dark); allow(g_main, dark); }
    if (flush) flush();
}

static void applyTheme() {
    computeColors();
    HBRUSH old[] = {g_brBg, g_brSurface, g_brInput, g_brStatus};
    g_brBg = CreateSolidBrush(kBg);
    g_brSurface = CreateSolidBrush(kSurface);
    g_brInput = CreateSolidBrush(kInput);
    g_brStatus = CreateSolidBrush(kStatusBg);
    for (HBRUSH b : old)
        if (b) DeleteObject(b);

    if (!g_list) return;
    bool dark = kThemes[g_view.theme].dark;
    applyWindowTheme(g_main);
    applyUxThemeMode(dark);
    SetWindowTheme(g_list, dark ? L"DarkMode_Explorer" : L"Explorer", nullptr);
    SetWindowTheme(g_desc, dark ? L"DarkMode_Explorer" : L"Explorer", nullptr);
    SetWindowTheme(g_header, dark ? L"DarkMode_ItemsView" : L"ItemsView", nullptr);
    ListView_SetBkColor(g_list, kSurface);
    ListView_SetTextBkColor(g_list, kSurface);
    ListView_SetTextColor(g_list, kText);
    if (g_statusColor != kOk && g_statusColor != kError) g_statusColor = kMuted;
    RedrawWindow(g_main, nullptr, nullptr, RDW_ERASE | RDW_INVALIDATE | RDW_ALLCHILDREN | RDW_FRAME);
}

// ---------------------------------------------------------------------------
// Меню «Таблица» и «Вид»
// ---------------------------------------------------------------------------
static void clearAll() {
    if (g_items.empty()) { setStatus(L"Таблица и так пуста", kMuted); return; }
    wstring q = L"Удалить все записи (" + std::to_wstring(g_items.size()) +
                L")?\nСтолбцы останутся. Копия данных на момент запуска лежит в inventory.txt.bak.";
    if (MessageBoxW(g_main, q.c_str(), L"Очистка таблицы", MB_YESNO | MB_ICONWARNING | MB_DEFBUTTON2) != IDYES)
        return;
    g_items.clear();
    saveData();
    clearForm();
    refreshList();
    showSummary();
    setStatus(L"Таблица очищена", kOk);
}

static int popupAt(HWND button, HMENU menu) {
    RECT r;
    GetWindowRect(button, &r);
    g_openMenuButton = button;
    InvalidateRect(button, nullptr, FALSE);
    TPMPARAMS tp{sizeof tp, r};
    int cmd = TrackPopupMenuEx(menu, TPM_RETURNCMD | TPM_LEFTALIGN | TPM_TOPALIGN | TPM_VERTICAL, r.left,
                               r.bottom + S(4), g_main, &tp);
    g_openMenuButton = nullptr;
    InvalidateRect(button, nullptr, FALSE);
    return cmd;
}

static void showTableMenu() {
    HMENU m = CreatePopupMenu();
    AppendMenuW(m, MF_STRING, IDM_IMPORT, L"Импорт…\tCtrl+I");
    AppendMenuW(m, MF_STRING, IDM_EXPORT, L"Экспорт…\tCtrl+E");
    AppendMenuW(m, MF_SEPARATOR, 0, nullptr);
    AppendMenuW(m, MF_STRING | ((int)g_cols.size() < kMaxColumns ? 0 : MF_GRAYED), IDM_ADDCOL,
                L"Добавить столбец…");
    AppendMenuW(m, MF_POPUP, (UINT_PTR)makeColumnsSubmenu(), L"Столбцы");
    AppendMenuW(m, MF_SEPARATOR, 0, nullptr);
    AppendMenuW(m, MF_STRING, IDM_OPENFOLDER, L"Открыть папку с данными");
    AppendMenuW(m, MF_STRING | (g_items.empty() ? MF_GRAYED : 0), IDM_CLEARALL, L"Очистить таблицу…");
    int cmd = popupAt(g_menuTable, m);
    DestroyMenu(m);
    if (handleColumnCommand(cmd)) return;
    switch (cmd) {
        case IDM_IMPORT: onImport(); break;
        case IDM_EXPORT: onExport(); break;
        case IDM_OPENFOLDER: ShellExecuteW(g_main, L"open", g_dataDir.c_str(), nullptr, nullptr, SW_SHOWNORMAL); break;
        case IDM_CLEARALL: clearAll(); break;
    }
}

static void showViewMenu() {
    auto radio = [](HMENU m, int base, int count, int current, auto nameOf) {
        for (int i = 0; i < count; ++i) AppendMenuW(m, MF_STRING, base + i, nameOf(i));
        CheckMenuRadioItem(m, base, base + count - 1, base + current, MF_BYCOMMAND);
    };
    HMENU theme = CreatePopupMenu(), accent = CreatePopupMenu(), font = CreatePopupMenu(), row = CreatePopupMenu();
    radio(theme, IDM_THEME0, kThemeCount, g_view.theme, [](int i) { return kThemes[i].name; });
    radio(accent, IDM_ACCENT0, kAccentCount, g_view.accent, [](int i) { return kAccents[i].name; });
    radio(font, IDM_FONT0, 3, g_view.font, [](int i) { return kFontNames[i]; });
    radio(row, IDM_ROW0, 3, g_view.row, [](int i) { return kRowNames[i]; });

    HMENU m = CreatePopupMenu();
    AppendMenuW(m, MF_POPUP, (UINT_PTR)theme, L"Тема");
    AppendMenuW(m, MF_POPUP, (UINT_PTR)accent, L"Акцентный цвет");
    AppendMenuW(m, MF_POPUP, (UINT_PTR)font, L"Размер шрифта");
    AppendMenuW(m, MF_POPUP, (UINT_PTR)row, L"Высота строк");
    AppendMenuW(m, MF_SEPARATOR, 0, nullptr);
    AppendMenuW(m, MF_STRING | (g_view.stripes ? MF_CHECKED : 0), IDM_STRIPES, L"Чередование строк");
    AppendMenuW(m, MF_STRING | (g_view.showForm ? MF_CHECKED : 0), IDM_SHOWFORM, L"Панель ввода");
    AppendMenuW(m, MF_STRING | (g_view.showStatus ? MF_CHECKED : 0), IDM_SHOWSTATUS, L"Строка состояния");
    AppendMenuW(m, MF_SEPARATOR, 0, nullptr);
    AppendMenuW(m, MF_STRING, IDM_RESETVIEW, L"Сбросить вид");
    int cmd = popupAt(g_menuView, m);
    DestroyMenu(m);
    if (!cmd) return;

    ViewSettings before = g_view;
    if (cmd >= IDM_THEME0 && cmd < IDM_THEME0 + kThemeCount) g_view.theme = cmd - IDM_THEME0;
    else if (cmd >= IDM_ACCENT0 && cmd < IDM_ACCENT0 + kAccentCount) g_view.accent = cmd - IDM_ACCENT0;
    else if (cmd >= IDM_FONT0 && cmd < IDM_FONT0 + 3) g_view.font = cmd - IDM_FONT0;
    else if (cmd >= IDM_ROW0 && cmd < IDM_ROW0 + 3) g_view.row = cmd - IDM_ROW0;
    else if (cmd == IDM_STRIPES) g_view.stripes = !g_view.stripes;
    else if (cmd == IDM_SHOWFORM) g_view.showForm = !g_view.showForm;
    else if (cmd == IDM_SHOWSTATUS) g_view.showStatus = !g_view.showStatus;
    else if (cmd == IDM_RESETVIEW) {
        g_view = ViewSettings();
        g_colW.clear();
        WritePrivateProfileSectionW(L"widths", L"", g_settingsPath.c_str());
        fitColumns();
    }

    if (g_view.font != before.font) {
        applyFonts();
        applyRowHeight();
    } else if (g_view.row != before.row) {
        applyRowHeight();
    }
    if (g_view.theme != before.theme || g_view.accent != before.accent) applyTheme();
    saveSettings();
    relayout();
    RedrawWindow(g_main, nullptr, nullptr, RDW_ERASE | RDW_INVALIDATE | RDW_ALLCHILDREN);
}

// ---------------------------------------------------------------------------
// Создание окна и раскладка
// ---------------------------------------------------------------------------
static void createControls() {
    g_menuTable = makeButton(g_main, IDB_MENU_TABLE, L"Таблица");
    g_menuView = makeButton(g_main, IDB_MENU_VIEW, L"Вид");

    g_search = makeEdit(g_main, IDC_SEARCH);
    SendMessageW(g_search, EM_SETCUEBANNER, TRUE, (LPARAM)L"Поиск по всем столбцам   (Ctrl+F)");

    const wchar_t* btn[kActionButtons] = {L"Добавить", L"Сохранить", L"Удалить", L"Выдать", L"Вернуть", L"Очистить"};
    for (int i = 0; i < kActionButtons; ++i) g_buttons[i] = makeButton(g_main, IDB_ADD + i, btn[i]);

    g_descLabel = makeLabel(g_main, L"ОПИСАНИЕ", g_fontLabel);
    g_desc = CreateWindowExW(0, L"EDIT", L"", WS_CHILD | WS_VISIBLE | WS_TABSTOP | WS_VSCROLL | ES_MULTILINE |
                             ES_AUTOVSCROLL | ES_WANTRETURN, 0, 0, 0, 0, g_main, (HMENU)(INT_PTR)IDC_DESC, g_inst, nullptr);
    SendMessageW(g_desc, WM_SETFONT, (WPARAM)g_font, TRUE);
    SendMessageW(g_desc, EM_SETLIMITTEXT, 3000, 0);

    g_list = CreateWindowExW(0, WC_LISTVIEWW, L"",
                             WS_CHILD | WS_VISIBLE | WS_TABSTOP | LVS_REPORT | LVS_SINGLESEL | LVS_SHOWSELALWAYS,
                             0, 0, 0, 0, g_main, (HMENU)IDC_LIST, g_inst, nullptr);
    ListView_SetExtendedListViewStyle(g_list, LVS_EX_FULLROWSELECT | LVS_EX_DOUBLEBUFFER);
    g_header = ListView_GetHeader(g_list);
    g_oldListProc = (WNDPROC)SetWindowLongPtrW(g_list, GWLP_WNDPROC, (LONG_PTR)listProc);

    g_status = makeLabel(g_main, L"", g_font);
    g_statusRight = makeLabel(g_main, L"Изменения сохраняются автоматически", g_font);
    SetWindowLongPtrW(g_statusRight, GWL_STYLE, GetWindowLongPtrW(g_statusRight, GWL_STYLE) | SS_RIGHT);

    SendMessageW(g_list, WM_SETFONT, (WPARAM)g_font, TRUE);
    applyRowHeight();
    applyTheme();
}

static int textWidth(HFONT f, const wchar_t* s) {
    HDC dc = GetDC(g_main);
    HGDIOBJ o = SelectObject(dc, f);
    SIZE sz{};
    GetTextExtentPoint32W(dc, s, lstrlenW(s), &sz);
    SelectObject(dc, o);
    ReleaseDC(g_main, dc);
    return sz.cx;
}

// Поля формы в панели идут в один столбец; если столбцов много (больше 5) — по два в ряд
static bool panelTwoCols() { return g_cols.size() > 5; }

static void layout(int W, int H) {
    const int m = S(20), gap = S(12), pad = S(18);
    const int px = kFontPx[g_view.font];
    const int editH = S(px + 8), boxH = editH + S(16), labelH = S(px + 2);
    HDWP dwp = BeginDeferWindowPos(40 + 2 * (int)g_edits.size());
    auto place = [&dwp](HWND h, int x, int y, int w, int hh, bool show = true) {
        dwp = DeferWindowPos(dwp, h, nullptr, x, y, std::max(0, w), std::max(0, hh),
                             SWP_NOZORDER | SWP_NOACTIVATE | (show ? SWP_SHOWWINDOW : SWP_HIDEWINDOW));
    };

    // Верхняя панель: значок, название, меню «Таблица» и «Вид», поиск справа
    int y = S(14), barH = S(40);
    int icon = S(32);
    g_brand = {m, y + (barH - icon) / 2, m + icon, y + (barH - icon) / 2 + icon};
    int x = g_brand.right + S(10) + textWidth(g_fontTitle, L"Инвентаризация") + S(22);
    int mh = S(34), my = y + (barH - mh) / 2;
    int w1 = textWidth(g_fontBold, L"Таблица") + S(46), w2 = textWidth(g_fontBold, L"Вид") + S(46);
    place(g_menuTable, x, my, w1, mh);
    place(g_menuView, x + w1 + S(4), my, w2, mh);
    int menusRight = x + w1 + S(4) + w2;

    int sw = std::min(S(360), W - m - menusRight - S(24));
    if (sw < S(160)) sw = S(160);
    g_searchBox = {W - m - sw, y + (barH - boxH) / 2, W - m, y + (barH - boxH) / 2 + boxH};
    place(g_search, g_searchBox.left + S(36), g_searchBox.top + (boxH - editH) / 2, sw - S(48), editH);
    y += barH + S(14);

    // Нижняя строка состояния
    int statusH = g_view.showStatus ? S(px + 18) : 0;
    g_statusBar = {0, H - statusH, W, H};
    int lh = S(px + 6), ly = H - statusH + (statusH - lh) / 2;
    int rightW = textWidth(g_font, L"Изменения сохраняются автоматически") + S(8);
    place(g_status, m, ly, W - 2 * m - rightW - S(40), lh, g_view.showStatus);
    place(g_statusRight, W - m - rightW, ly, rightW, lh, g_view.showStatus);

    int bottom = H - statusH - S(14);
    size_t n = g_edits.size();
    g_boxes.assign(n, RECT{});
    int tableRight = W - m;

    if (g_view.showForm) {
        // Вертикальная панель справа: поля, описание, кнопки
        bool two = panelTwoCols();
        int pw = two ? S(420) : S(350);
        pw = std::min(pw, std::max(S(280), W / 2 - m));
        g_formCard = {W - m - pw, y, W - m, std::max(y + S(300), bottom)};
        tableRight = g_formCard.left - S(14);

        int px0 = g_formCard.left + pad, inner = pw - 2 * pad, py = y + pad;
        g_panelTitle = {px0, py, px0 + inner, py + S(26)};
        py += S(26) + S(10);

        int perRow = two ? 2 : 1;
        int cw = (inner - (perRow - 1) * gap) / perRow;
        for (size_t i = 0; i < n; ++i) {
            int fx = px0 + (int)(i % perRow) * (cw + gap);
            place(g_labels[i], fx + S(2), py, cw, labelH);
            g_boxes[i] = {fx, py + labelH + S(6), fx + cw, py + labelH + S(6) + boxH};
            place(g_edits[i], fx + S(12), g_boxes[i].top + (boxH - editH) / 2, cw - S(24), editH);
            if ((int)(i % perRow) == perRow - 1 || i + 1 == n) py += labelH + S(6) + boxH + S(10);
        }

        // Кнопки внизу панели: две колонки по три
        int bh = S(38), bgap = S(8);
        int btnTop = g_formCard.bottom - pad - 3 * bh - 2 * bgap;
        int bw = (inner - bgap) / 2;
        const int order[6] = {0, 1, 3, 4, 2, 5};  // Добавить Сохранить / Выдать Вернуть / Удалить Очистить
        for (int k = 0; k < 6; ++k)
            place(g_buttons[order[k]], px0 + (k % 2) * (bw + bgap), btnTop + (k / 2) * (bh + bgap), bw, bh);

        // Описание занимает всё оставшееся место
        place(g_descLabel, px0 + S(2), py, inner, labelH);
        int dTop = py + labelH + S(6), dBottom = std::max(dTop + S(60), btnTop - S(14));
        g_descBox = {px0, dTop, px0 + inner, dBottom};
        place(g_desc, px0 + S(10), dTop + S(8), inner - S(20), (dBottom - dTop) - S(16));
    } else {
        for (size_t i = 0; i < n; ++i) {
            place(g_labels[i], 0, 0, 0, 0, false);
            place(g_edits[i], 0, 0, 0, 0, false);
        }
        for (HWND b : g_buttons) place(b, 0, 0, 0, 0, false);
        place(g_desc, 0, 0, 0, 0, false);
        place(g_descLabel, 0, 0, 0, 0, false);
        g_formCard = {};
    }

    // Таблица слева
    g_tableCard = {m, y, tableRight, std::max(y + S(80), bottom)};
    int in = S(6);
    place(g_list, g_tableCard.left + in, g_tableCard.top + in, g_tableCard.right - g_tableCard.left - 2 * in,
          g_tableCard.bottom - g_tableCard.top - 2 * in);
    EndDeferWindowPos(dwp);
    fitColumns();
}

// ---------------------------------------------------------------------------
// Главное окно
// ---------------------------------------------------------------------------
static LRESULT CALLBACK wndProc(HWND h, UINT m, WPARAM w, LPARAM l) {
    switch (m) {
        case WM_CREATE:
            g_main = h;
            applyWindowTheme(h);
            createControls();
            loadData();
            rebuildColumnsUi();
            showSummary();
            return 0;

        case WM_SIZE:
            if (g_list) {
                layout(LOWORD(l), HIWORD(l));
                InvalidateRect(h, nullptr, TRUE);
            }
            return 0;

        case WM_GETMINMAXINFO: {
            auto* mm = (MINMAXINFO*)l;
            int px = kFontPx[g_view.font];
            int rows = panelTwoCols() ? ((int)g_cols.size() + 1) / 2 : (int)g_cols.size();
            int panel = g_view.showForm ? 18 + 36 + rows * (2 * px + 42) + (px + 8) + 90 + 14 + 130 + 18 : 300;
            mm->ptMinTrackSize = {S(980), S(68 + 33 + 14 + 14 + std::max(panel, 300))};
            return 0;
        }

        case WM_ERASEBKGND: {
            RECT rc;
            GetClientRect(h, &rc);
            FillRect((HDC)w, &rc, g_brBg);
            return 1;
        }

        case WM_PAINT: {
            PAINTSTRUCT ps;
            HDC dc = BeginPaint(h, &ps);
            paintMain(dc);
            if (g_view.showStatus) {
                // галочка перед «Изменения сохраняются автоматически»
                RECT r;
                GetWindowRect(g_statusRight, &r);
                MapWindowPoints(nullptr, h, (POINT*)&r, 2);
                RECT ir = {r.left - S(24), r.top, r.left - S(4), r.bottom};
                SelectObject(dc, g_fontIconSmall);
                SetBkMode(dc, TRANSPARENT);
                SetTextColor(dc, kOk);
                DrawTextW(dc, L"\uE73E", 1, &ir, DT_RIGHT | DT_VCENTER | DT_SINGLELINE);
            }
            EndPaint(h, &ps);
            return 0;
        }

        case WM_CTLCOLORSTATIC: {
            HDC dc = (HDC)w;
            HWND c = (HWND)l;
            if (c == g_status || c == g_statusRight) {
                SetBkColor(dc, kStatusBg);
                SetTextColor(dc, c == g_status ? g_statusColor : kMuted);
                return (LRESULT)g_brStatus;
            }
            SetBkColor(dc, kSurface);   // подписи полей лежат на карточке формы
            SetTextColor(dc, kMuted);
            return (LRESULT)g_brSurface;
        }

        case WM_CTLCOLOREDIT: {
            HDC dc = (HDC)w;
            SetBkColor(dc, kInput);
            SetTextColor(dc, kText);
            return (LRESULT)g_brInput;
        }

        case WM_DRAWITEM:
            drawButton((const DRAWITEMSTRUCT*)l);
            return TRUE;

        case WM_NOTIFY: {
            auto* nh = (LPNMHDR)l;
            if (nh->idFrom == IDC_LIST) {
                if (nh->code == NM_CUSTOMDRAW) return listCustomDraw((LPNMLVCUSTOMDRAW)l);
                if (nh->code == LVN_COLUMNCLICK) onSort(((LPNMLISTVIEW)l)->iSubItem);
                if (nh->code == LVN_ITEMCHANGED) {
                    auto* lv = (LPNMLISTVIEW)l;
                    if ((lv->uChanged & LVIF_STATE) && (lv->uNewState & LVIS_SELECTED) &&
                        !(lv->uOldState & LVIS_SELECTED))
                        fillForm((int)lv->lParam);
                }
                if (nh->code == LVN_KEYDOWN && ((LPNMLVKEYDOWN)l)->wVKey == VK_DELETE) onDelete();
            }
            return 0;
        }

        case WM_COMMAND: {
            int id = LOWORD(w), code = HIWORD(w);
            if (id == IDC_SEARCH && code == EN_CHANGE) { refreshList(selectedIndex()); return 0; }
            if (id == IDC_DESC && code == EN_CHANGE) {
                int idx = selectedIndex();
                if (!g_filling && idx >= 0) {  // описание выбранной записи сохраняется сразу
                    g_items[idx].desc = getDesc();
                    saveData();
                }
                return 0;
            }
            if (code == EN_SETFOCUS || code == EN_KILLFOCUS) {
                InvalidateRect(h, nullptr, FALSE);
                return 0;
            }
            switch (id) {
                case IDOK:  // Enter в поле формы
                    if (GetFocus() == g_search || GetFocus() == g_desc || !g_view.showForm) return 0;
                    selectedIndex() >= 0 ? onEdit() : onAdd();
                    return 0;
                case IDCANCEL:  // Esc
                    if (GetFocus() == g_search) SetWindowTextW(g_search, L"");
                    else clearForm();
                    return 0;
                case IDB_ADD: onAdd(); return 0;
                case IDB_EDIT: onEdit(); return 0;
                case IDB_DELETE: onDelete(); return 0;
                case IDB_ISSUE: onIssue(); return 0;
                case IDB_RETURN: onReturn(); return 0;
                case IDB_CLEAR: clearForm(); showSummary(); return 0;
                case IDB_MENU_TABLE: showTableMenu(); return 0;
                case IDB_MENU_VIEW: showViewMenu(); return 0;
            }
            break;
        }

        case WM_CLOSE:
            saveData();
            saveSettings();
            DestroyWindow(h);
            return 0;

        case WM_DESTROY:
            PostQuitMessage(0);
            return 0;
    }
    return DefWindowProcW(h, m, w, l);
}

int WINAPI wWinMain(HINSTANCE inst, HINSTANCE, PWSTR, int show) {
    g_inst = inst;
    SetProcessDPIAware();
    HDC sdc = GetDC(nullptr);
    g_dpi = GetDeviceCaps(sdc, LOGPIXELSY);
    ReleaseDC(nullptr, sdc);

    INITCOMMONCONTROLSEX icc{sizeof icc, ICC_LISTVIEW_CLASSES | ICC_STANDARD_CLASSES};
    InitCommonControlsEx(&icc);

    initDataPath();
    g_dataDir = g_dataPath.substr(0, g_dataPath.find_last_of(L"\\/"));
    g_settingsPath = g_dataDir + L"\\settings.ini";
    loadSettings();
    applyTheme();
    applyFonts();
    applyUxThemeMode(kThemes[g_view.theme].dark);  // до создания окна — чтобы меню сразу были в цвет темы

    WNDCLASSEXW wc{};
    wc.cbSize = sizeof wc;
    wc.lpfnWndProc = wndProc;
    wc.hInstance = inst;
    wc.hCursor = LoadCursor(nullptr, IDC_ARROW);
    wc.hIcon = LoadIcon(nullptr, IDI_APPLICATION);
    wc.lpszClassName = L"InventoryApp";
    RegisterClassExW(&wc);

    HWND hwnd = CreateWindowExW(0, wc.lpszClassName, L"Инвентаризация", WS_OVERLAPPEDWINDOW | WS_CLIPCHILDREN,
                                CW_USEDEFAULT, CW_USEDEFAULT, S(1180), S(740), nullptr, nullptr, inst, nullptr);
    ShowWindow(hwnd, show);
    UpdateWindow(hwnd);
    if (!g_edits.empty() && g_view.showForm) SetFocus(g_edits[0]);

    MSG msg;
    while (GetMessageW(&msg, nullptr, 0, 0)) {
        if (msg.message == WM_KEYDOWN && GetKeyState(VK_CONTROL) < 0 && GetAncestor(msg.hwnd, GA_ROOT) == hwnd) {
            if (msg.wParam == 'I') { onImport(); continue; }
            if (msg.wParam == 'E') { onExport(); continue; }
            if (msg.wParam == 'F') { SetFocus(g_search); SendMessageW(g_search, EM_SETSEL, 0, -1); continue; }
        }
        if (!IsDialogMessageW(hwnd, &msg)) {
            TranslateMessage(&msg);
            DispatchMessageW(&msg);
        }
    }
    return 0;
}
