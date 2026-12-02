// Программа инвентаризации
// Столбцы: Вещь | Количество | Местонахождение | Кому выдано
// Данные автоматически сохраняются в файл inventory.txt (UTF-8, поля через табуляцию).
//
// Сборка: g++ -std=c++17 -O2 main.cpp -o inventory.exe

#include <algorithm>
#include <cwctype>
#include <fstream>
#include <iostream>
#include <limits>
#include <sstream>
#include <string>
#include <vector>

#ifdef _WIN32
#include <fcntl.h>
#include <io.h>
#include <windows.h>
#else
#include <clocale>
#include <codecvt>
#include <locale>
#endif

using std::wstring;

// ---------------------------------------------------------------------------
// Кодировки: внутри программы используем wstring, в файле храним UTF-8
// ---------------------------------------------------------------------------
static std::string toUtf8(const wstring& w) {
#ifdef _WIN32
    if (w.empty()) return {};
    int len = WideCharToMultiByte(CP_UTF8, 0, w.c_str(), (int)w.size(), nullptr, 0, nullptr, nullptr);
    std::string s(len, '\0');
    WideCharToMultiByte(CP_UTF8, 0, w.c_str(), (int)w.size(), &s[0], len, nullptr, nullptr);
    return s;
#else
    return std::wstring_convert<std::codecvt_utf8<wchar_t>>().to_bytes(w);
#endif
}

static wstring fromUtf8(const std::string& s) {
#ifdef _WIN32
    if (s.empty()) return {};
    int len = MultiByteToWideChar(CP_UTF8, 0, s.c_str(), (int)s.size(), nullptr, 0);
    wstring w(len, L'\0');
    MultiByteToWideChar(CP_UTF8, 0, s.c_str(), (int)s.size(), &w[0], len);
    return w;
#else
    return std::wstring_convert<std::codecvt_utf8<wchar_t>>().from_bytes(s);
#endif
}

static void setupConsole() {
#ifdef _WIN32
    // Ввод и вывод в UTF-16: корректно работает с кириллицей в консоли Windows
    _setmode(_fileno(stdout), _O_U16TEXT);
    _setmode(_fileno(stdin), _O_U16TEXT);
#else
    std::setlocale(LC_ALL, "");
    std::locale::global(std::locale(""));
    std::wcout.imbue(std::locale());
    std::wcin.imbue(std::locale());
#endif
}

// ---------------------------------------------------------------------------
// Данные
// ---------------------------------------------------------------------------
struct Item {
    wstring name;      // Вещь
    int quantity = 0;  // Количество
    wstring location;  // Местонахождение
    wstring issuedTo;  // Кому выдано (пусто — на складе)
};

static const char* kDataFile = "inventory.txt";
static std::vector<Item> items;

static wstring trim(const wstring& s) {
    size_t b = 0, e = s.size();
    while (b < e && std::iswspace(s[b])) ++b;
    while (e > b && std::iswspace(s[e - 1])) --e;
    return s.substr(b, e - b);
}

static wstring toLower(wstring s) {
    for (auto& c : s) c = (wchar_t)std::towlower(c);
    return s;
}

// Табуляции и переводы строк внутри полей сломали бы формат файла
static wstring sanitize(wstring s) {
    for (auto& c : s)
        if (c == L'\t' || c == L'\n' || c == L'\r') c = L' ';
    return trim(s);
}

static void saveData() {
    std::ofstream out(kDataFile, std::ios::binary | std::ios::trunc);
    if (!out) {
        std::wcout << L"Ошибка: не удалось сохранить файл " << kDataFile << L"\n";
        return;
    }
    for (const auto& it : items) {
        out << toUtf8(it.name) << '\t' << it.quantity << '\t'
            << toUtf8(it.location) << '\t' << toUtf8(it.issuedTo) << '\n';
    }
}

static void loadData() {
    std::ifstream in(kDataFile, std::ios::binary);
    if (!in) return;  // файла ещё нет — начинаем с пустого списка
    std::string line;
    while (std::getline(in, line)) {
        if (!line.empty() && line.back() == '\r') line.pop_back();
        if (line.empty()) continue;
        std::vector<std::string> f;
        std::stringstream ss(line);
        std::string part;
        while (std::getline(ss, part, '\t')) f.push_back(part);
        if (line.back() == '\t') f.push_back("");
        if (f.size() < 3) continue;
        Item it;
        it.name = fromUtf8(f[0]);
        try { it.quantity = std::stoi(f[1]); } catch (...) { it.quantity = 0; }
        it.location = fromUtf8(f[2]);
        it.issuedTo = f.size() > 3 ? fromUtf8(f[3]) : L"";
        items.push_back(it);
    }
}

// ---------------------------------------------------------------------------
// Ввод
// ---------------------------------------------------------------------------
static wstring readLine(const wstring& prompt) {
    std::wcout << prompt;
    wstring s;
    if (!std::getline(std::wcin, s)) {
        // Конец ввода (Ctrl+Z / Ctrl+D) — сохраняемся и выходим
        saveData();
        std::wcout << L"\n";
        std::exit(0);
    }
    return trim(s);
}

static wstring readNonEmpty(const wstring& prompt) {
    while (true) {
        wstring s = sanitize(readLine(prompt));
        if (!s.empty()) return s;
        std::wcout << L"Поле не может быть пустым.\n";
    }
}

// Целое число в диапазоне [minV, maxV]. Пустой ввод -> defaultV (если задан)
static int readInt(const wstring& prompt, int minV, int maxV, const int* defaultV = nullptr) {
    while (true) {
        wstring s = readLine(prompt);
        if (s.empty() && defaultV) return *defaultV;
        try {
            size_t pos = 0;
            long long v = std::stoll(s, &pos);
            if (pos == s.size() && v >= minV && v <= maxV) return (int)v;
        } catch (...) {
        }
        std::wcout << L"Введите целое число от " << minV << L" до " << maxV << L".\n";
    }
}

// Выбор записи по номеру из таблицы. Возвращает индекс или -1
static int selectItem(const wstring& action) {
    if (items.empty()) {
        std::wcout << L"Список пуст.\n";
        return -1;
    }
    int zero = 0;
    int n = readInt(L"Номер записи для действия \"" + action + L"\" (Enter — отмена): ", 0,
                    (int)items.size(), &zero);
    return n == 0 ? -1 : n - 1;
}

// ---------------------------------------------------------------------------
// Таблица
// ---------------------------------------------------------------------------
static wstring issuedText(const Item& it) {
    return it.issuedTo.empty() ? L"—" : it.issuedTo;
}

static wstring pad(const wstring& s, size_t width) {
    return s.size() >= width ? s : s + wstring(width - s.size(), L' ');
}

static void printTable(const std::vector<size_t>& idx) {
    const wstring h[5] = {L"№", L"Вещь", L"Количество", L"Местонахождение", L"Кому выдано"};
    size_t w[5];
    for (int i = 0; i < 5; ++i) w[i] = h[i].size();
    for (size_t i : idx) {
        const Item& it = items[i];
        w[0] = std::max(w[0], std::to_wstring(i + 1).size());
        w[1] = std::max(w[1], it.name.size());
        w[2] = std::max(w[2], std::to_wstring(it.quantity).size());
        w[3] = std::max(w[3], it.location.size());
        w[4] = std::max(w[4], issuedText(it).size());
    }

    auto line = [&]() {
        std::wcout << L"+";
        for (size_t x : w) std::wcout << wstring(x + 2, L'-') << L"+";
        std::wcout << L"\n";
    };
    auto row = [&](const wstring c[5]) {
        std::wcout << L"|";
        for (int i = 0; i < 5; ++i) std::wcout << L" " << pad(c[i], w[i]) << L" |";
        std::wcout << L"\n";
    };

    line();
    row(h);
    line();
    long long total = 0;
    for (size_t i : idx) {
        const Item& it = items[i];
        const wstring c[5] = {std::to_wstring(i + 1), it.name, std::to_wstring(it.quantity),
                              it.location, issuedText(it)};
        row(c);
        total += it.quantity;
    }
    line();
    std::wcout << L"Записей: " << idx.size() << L", всего единиц: " << total << L"\n";
}

static void showAll() {
    if (items.empty()) {
        std::wcout << L"Список пуст. Добавьте первую вещь (пункт 2).\n";
        return;
    }
    std::vector<size_t> idx(items.size());
    for (size_t i = 0; i < idx.size(); ++i) idx[i] = i;
    printTable(idx);
}

// ---------------------------------------------------------------------------
// Действия
// ---------------------------------------------------------------------------
static void addItem() {
    Item it;
    it.name = readNonEmpty(L"Вещь: ");
    it.quantity = readInt(L"Количество: ", 1, 1000000000);
    it.location = readNonEmpty(L"Местонахождение: ");
    it.issuedTo = sanitize(readLine(L"Кому выдано (Enter — никому, на складе): "));
    items.push_back(it);
    saveData();
    std::wcout << L"Добавлено под номером " << items.size() << L".\n";
}

static void editItem() {
    int i = selectItem(L"изменить");
    if (i < 0) return;
    Item& it = items[i];
    std::wcout << L"Enter — оставить прежнее значение. Для поля \"Кому выдано\" введите - чтобы очистить.\n";

    wstring s = sanitize(readLine(L"Вещь [" + it.name + L"]: "));
    if (!s.empty()) it.name = s;

    int q = it.quantity;
    it.quantity = readInt(L"Количество [" + std::to_wstring(q) + L"]: ", 0, 1000000000, &q);

    s = sanitize(readLine(L"Местонахождение [" + it.location + L"]: "));
    if (!s.empty()) it.location = s;

    s = sanitize(readLine(L"Кому выдано [" + issuedText(it) + L"]: "));
    if (s == L"-") it.issuedTo.clear();
    else if (!s.empty()) it.issuedTo = s;

    saveData();
    std::wcout << L"Запись обновлена.\n";
}

static void deleteItem() {
    int i = selectItem(L"удалить");
    if (i < 0) return;
    wstring ans = toLower(readLine(L"Удалить \"" + items[i].name + L"\"? (д/н): "));
    if (ans == L"д" || ans == L"да" || ans == L"y" || ans == L"yes") {
        items.erase(items.begin() + i);
        saveData();
        std::wcout << L"Удалено.\n";
    } else {
        std::wcout << L"Отменено.\n";
    }
}

// Выдача: можно выдать часть — тогда запись делится на две
static void issueItem() {
    int i = selectItem(L"выдать");
    if (i < 0) return;
    if (!items[i].issuedTo.empty()) {
        std::wcout << L"Эта запись уже выдана: " << items[i].issuedTo
                   << L". Сначала оформите возврат (пункт 6).\n";
        return;
    }
    if (items[i].quantity <= 0) {
        std::wcout << L"Количество равно 0 — выдавать нечего.\n";
        return;
    }
    wstring who = readNonEmpty(L"Кому выдать: ");
    int all = items[i].quantity;
    int n = readInt(L"Сколько выдать (1-" + std::to_wstring(all) + L", Enter — все): ", 1, all, &all);

    if (n == items[i].quantity) {
        items[i].issuedTo = who;
    } else {
        Item part = items[i];
        part.quantity = n;
        part.issuedTo = who;
        items[i].quantity -= n;
        items.insert(items.begin() + i + 1, part);
    }
    saveData();
    std::wcout << L"Выдано: " << n << L" шт. -> " << who << L".\n";
}

// Возврат: запись снова на складе; объединяется с такой же вещью в том же месте
static void returnItem() {
    int i = selectItem(L"вернуть");
    if (i < 0) return;
    if (items[i].issuedTo.empty()) {
        std::wcout << L"Эта вещь и так на складе.\n";
        return;
    }
    wstring loc = sanitize(readLine(L"Куда вернуть [" + items[i].location + L"]: "));
    if (!loc.empty()) items[i].location = loc;
    items[i].issuedTo.clear();

    for (size_t j = 0; j < items.size(); ++j) {
        if ((int)j != i && items[j].issuedTo.empty() &&
            toLower(items[j].name) == toLower(items[i].name) &&
            toLower(items[j].location) == toLower(items[i].location)) {
            items[j].quantity += items[i].quantity;
            items.erase(items.begin() + i);
            break;
        }
    }
    saveData();
    std::wcout << L"Возврат оформлен.\n";
}

static void searchItems() {
    wstring q = toLower(readNonEmpty(L"Что искать (по любому столбцу): "));
    std::vector<size_t> idx;
    for (size_t i = 0; i < items.size(); ++i) {
        const Item& it = items[i];
        wstring all = toLower(it.name + L"\n" + it.location + L"\n" + it.issuedTo);
        if (all.find(q) != wstring::npos) idx.push_back(i);
    }
    if (idx.empty()) std::wcout << L"Ничего не найдено.\n";
    else printTable(idx);
}

static void sortItems() {
    std::wcout << L"Сортировать по: 1 — вещи, 2 — количеству, 3 — местонахождению, 4 — кому выдано\n";
    int k = readInt(L"Выбор: ", 1, 4);
    std::stable_sort(items.begin(), items.end(), [k](const Item& a, const Item& b) {
        switch (k) {
            case 1: return toLower(a.name) < toLower(b.name);
            case 2: return a.quantity > b.quantity;
            case 3: return toLower(a.location) < toLower(b.location);
            default: return toLower(a.issuedTo) < toLower(b.issuedTo);
        }
    });
    saveData();
    showAll();
}

// ---------------------------------------------------------------------------
int main() {
    setupConsole();
    loadData();

    std::wcout << L"=== Инвентаризация ===\n";
    std::wcout << L"Загружено записей: " << items.size() << L" (файл " << kDataFile << L")\n";

    while (true) {
        std::wcout << L"\n"
                      L"1. Показать всё\n"
                      L"2. Добавить вещь\n"
                      L"3. Изменить запись\n"
                      L"4. Удалить запись\n"
                      L"5. Выдать\n"
                      L"6. Вернуть\n"
                      L"7. Поиск\n"
                      L"8. Сортировка\n"
                      L"0. Выход\n";
        int choice = readInt(L"> ", 0, 8);
        std::wcout << L"\n";
        switch (choice) {
            case 1: showAll(); break;
            case 2: addItem(); break;
            case 3: editItem(); break;
            case 4: deleteItem(); break;
            case 5: issueItem(); break;
            case 6: returnItem(); break;
            case 7: searchItems(); break;
            case 8: sortItems(); break;
            case 0:
                saveData();
                std::wcout << L"Данные сохранены. До свидания.\n";
                return 0;
        }
    }
}
