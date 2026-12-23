// sapi32_tts.exe - speaks with Windows (SAPI 5) voices that only exist as 32-bit, such as Loquendo's, into WAV files,
// for TF2Speech: a 64-bit program can't load them. MIT licence (part of TF2Speech). It uses Windows' own speech
// interface and nothing else; the voices have to be installed on the PC.
//
// Runs as a helper, with the same commands as sapi4_tts.exe: one per line on stdin (UTF-8, fields separated by tabs).
//   LIST                                          -> "VOICE\t<name>\t<registry key>\t<maker>\t<gender>" lines, then "END"
//   SPEAK\t<name>\t-\t-\t<wav path>\t<text>       -> "OK" or "ERR <reason>"
//   QUIT
// LIST only reads what is registered; a voice is not loaded before it is asked to speak.

#include <windows.h>
#include <sapi.h>
#include <stdio.h>
#include <string>
#include <vector>

// ---------------------------------------------------------------- helpers
static std::wstring widen(const std::string &s) {
    if (s.empty()) return std::wstring();
    int n = MultiByteToWideChar(CP_UTF8, 0, s.data(), (int)s.size(), nullptr, 0);
    std::wstring w(n, L'\0');
    MultiByteToWideChar(CP_UTF8, 0, s.data(), (int)s.size(), &w[0], n);
    return w;
}
static std::string narrow(const wchar_t *w) {
    if (!w) return std::string();
    int n = WideCharToMultiByte(CP_UTF8, 0, w, -1, nullptr, 0, nullptr, nullptr);
    std::string s(n > 0 ? n - 1 : 0, '\0');
    if (n > 1) WideCharToMultiByte(CP_UTF8, 0, w, -1, &s[0], n, nullptr, nullptr);
    for (auto &c : s) if (c == '\t' || c == '\r' || c == '\n') c = ' ';  // nothing that would break the protocol
    return s;
}
static std::vector<std::string> split_tabs(const std::string &line, size_t max_fields) {
    std::vector<std::string> out;
    size_t start = 0;
    while (out.size() + 1 < max_fields) {
        size_t tab = line.find('\t', start);
        if (tab == std::string::npos) break;
        out.push_back(line.substr(start, tab - start));
        start = tab + 1;
    }
    out.push_back(line.substr(start));
    return out;
}
static void reply(const std::string &s) { fputs(s.c_str(), stdout); fputc('\n', stdout); fflush(stdout); }
static std::string failed(const char *what, HRESULT hr) {
    char text[120];
    sprintf_s(text, "%s (0x%08lX)", what, (unsigned long)hr);
    return text;
}

struct Bstr {
    BSTR s = nullptr;
    Bstr() {}
    explicit Bstr(const wchar_t *w) : s(SysAllocString(w)) {}
    ~Bstr() { SysFreeString(s); }
    Bstr(const Bstr &) = delete;
    Bstr &operator=(const Bstr &) = delete;
};

// ---------------------------------------------------------------- voices
static ISpeechVoice *g_voice = nullptr;
static std::wstring g_name;

// Calls use(token, name) for every registered voice until it returns true
template <class F> static void each_voice(F use) {
    ISpeechObjectTokens *all = nullptr;
    Bstr none(L"");
    if (FAILED(g_voice->GetVoices(none.s, none.s, &all)) || !all) return;
    long count = 0;
    all->get_Count(&count);
    for (long i = 0; i < count; i++) {
        ISpeechObjectToken *token = nullptr;
        if (FAILED(all->Item(i, &token)) || !token) continue;
        Bstr name;
        bool enough = SUCCEEDED(token->GetDescription(0, &name.s)) && name.s && use(token, name.s);
        token->Release();
        if (enough) break;
    }
    all->Release();
}

static std::string attribute(ISpeechObjectToken *token, const wchar_t *which) {
    Bstr key(which), value;
    return SUCCEEDED(token->GetAttribute(key.s, &value.s)) ? narrow(value.s) : std::string();
}

static void list_voices() {
    each_voice([](ISpeechObjectToken *token, const wchar_t *name) {
        Bstr id;
        token->get_Id(&id.s);
        reply("VOICE\t" + narrow(name) + "\t" + narrow(id.s) + "\t" + attribute(token, L"Vendor") + "\t" +
              attribute(token, L"Gender"));
        return false;
    });
    reply("END");
}

static std::string select_voice(const std::wstring &name) {
    if (name == g_name) return "";
    HRESULT hr = S_FALSE;
    each_voice([&](ISpeechObjectToken *token, const wchar_t *found) {
        if (_wcsicmp(found, name.c_str()) != 0) return false;
        hr = g_voice->putref_Voice(token);
        return true;
    });
    if (hr == S_FALSE) return "no such 32-bit voice";
    if (FAILED(hr)) { g_name.clear(); return failed("the voice couldn't be started", hr); }
    g_name = name;
    return "";
}

static std::string speak(const std::wstring &name, const std::wstring &path, const std::wstring &text) {
    std::string err = select_voice(name);
    if (!err.empty()) return err;
    ISpeechFileStream *file = nullptr;
    HRESULT hr = CoCreateInstance(__uuidof(SpFileStream), nullptr, CLSCTX_ALL, __uuidof(ISpeechFileStream), (void **)&file);
    if (FAILED(hr)) return failed("no file stream", hr);
    ISpeechAudioFormat *format = nullptr;
    if (SUCCEEDED(file->get_Format(&format)) && format) {
        format->put_Type(SAFT44kHz16BitMono);  // what TF2Speech asks of the 64-bit voices too
        file->putref_Format(format);
        format->Release();
    }
    Bstr where(path.c_str()), what(text.c_str());
    hr = file->Open(where.s, SSFMCreateForWrite, VARIANT_FALSE);
    if (FAILED(hr)) { file->Release(); return failed("couldn't create the WAV file", hr); }
    g_voice->put_AllowAudioOutputFormatChangesOnNextSet(VARIANT_FALSE);
    hr = g_voice->putref_AudioOutputStream(file);
    if (FAILED(hr)) err = failed("the voice can't write to a file", hr);
    long number = 0;
    if (err.empty()) {
        hr = g_voice->Speak(what.s, (SpeechVoiceSpeakFlags)(SVSFIsNotXML | SVSFlagsAsync), &number);
        if (FAILED(hr)) err = failed("the voice refused the text", hr);
    }
    if (err.empty()) {
        // Old voices may need this thread's window messages, so keep them flowing until it is done
        ULONGLONG deadline = GetTickCount64() + 30000 + (ULONGLONG)text.size() * 200;
        VARIANT_BOOL done = VARIANT_FALSE;
        while (!done && GetTickCount64() < deadline) {
            MSG msg;
            while (PeekMessageW(&msg, nullptr, 0, 0, PM_REMOVE)) { TranslateMessage(&msg); DispatchMessageW(&msg); }
            hr = g_voice->WaitUntilDone(10, &done);
            if (FAILED(hr)) break;
        }
        if (FAILED(hr)) err = failed("the voice failed", hr);
        else if (!done) err = "timed out";
    }
    file->Close();
    g_voice->putref_AudioOutputStream(nullptr);
    file->Release();
    if (!err.empty()) g_name.clear();  // set it up afresh next time
    return err;
}

int main() {
    SetErrorMode(SEM_FAILCRITICALERRORS | SEM_NOGPFAULTERRORBOX);
    if (FAILED(CoInitialize(nullptr))) { reply("ERR COM"); return 1; }
    HRESULT hr = CoCreateInstance(__uuidof(SpVoice), nullptr, CLSCTX_ALL, __uuidof(ISpeechVoice), (void **)&g_voice);
    if (FAILED(hr) || !g_voice) { reply("ERR " + failed("Windows speech isn't available", hr)); return 1; }
    g_voice->put_Volume(100);
    g_voice->put_Rate(0);
    static char buf[1 << 16];
    while (fgets(buf, sizeof(buf), stdin)) {
        std::string line(buf);
        while (!line.empty() && (line.back() == '\n' || line.back() == '\r')) line.pop_back();
        if (line == "QUIT") break;
        if (line == "LIST") { list_voices(); continue; }
        if (line.rfind("SPEAK\t", 0) == 0) {
            auto f = split_tabs(line, 6);
            if (f.size() < 6) { reply("ERR bad command"); continue; }
            std::string err = speak(widen(f[1]), widen(f[4]), widen(f[5]));
            reply(err.empty() ? "OK" : "ERR " + err);
            continue;
        }
        reply("ERR unknown command");
    }
    g_voice->Release();
    CoUninitialize();
    return 0;
}
