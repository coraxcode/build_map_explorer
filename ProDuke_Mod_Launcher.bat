@if (@X)==(@Y) @end /* ProDuke Launcher - Batch/JScript hybrid
@echo off
setlocal EnableExtensions DisableDelayedExpansion
title ProDuke Mod Launcher v1.1
pushd "%~dp0" 2>nul
if errorlevel 1 (
    echo ERROR: Unable to access the launcher folder.
    echo Press any key to close...
    pause >nul
    exit /b 1
)
"%SystemRoot%\System32\cscript.exe" //Nologo //E:JScript "%~f0"
set "PD_RC=%ERRORLEVEL%"
popd
if not "%PD_RC%"=="0" (
    echo Press any key to close...
    pause >nul
)
exit /b %PD_RC%
*/

// ProDuke Mod Launcher 1.1
// Windows Script Host / JScript 5.x (ES3). Native GRP readers: ADO/MSXML and MSI.
// Keep this file in the same folder as produke.exe and your mods.
// No extraction, installation, downloads, registry writes or admin rights.

var EXE = "produke.exe";
var PAGE_SIZE = 15;
var MAX_ENTRIES = 500000;
var fs, shell, root;

function out(s) {
    WScript.StdOut.WriteLine(String(s));
}
function ask(s) {
    WScript.StdOut.Write(s);
    try {
        return String(WScript.StdIn.ReadLine()).replace(/^\s+|\s+$/g, "");
    } catch (e) {
        return "Q";
    }
}
function pauseMenu() {
    ask("Press ENTER to continue...");
}
function heading(s) {
    out("");
    out("============================================================");
    out("  PRODUKE MOD LAUNCHER v1.1  |  " + s);
    out("============================================================");
}
function errorText(e) {
    return String(e.description || e.message || e);
}
function upper(s) {
    return String(s).toUpperCase();
}
function compareNames(a, b) {
    var x = upper(a), y = upper(b);
    if (x < y) return -1;
    if (x > y) return 1;
    return 0;
}
function displayName(s) {
    // Do not print terminal control characters from malformed archives.
    return String(s).replace(/[\x00-\x1f\x7f]/g, "?");
}
function isSafeName(s) {
    // Run() expands percent-delimited environment variables. Reject them
    // rather than risking a different filename. GRP entries are flat names.
    return s.length > 0 && !/[\x00-\x1f\x7f"%\\\/:<>|?*]/.test(s);
}
function extension(name) {
    var i = name.lastIndexOf(".");
    return i >= 0 ? upper(name.substr(i + 1)) : "";
}
function stem(name) {
    var i = name.lastIndexOf(".");
    return upper(i >= 0 ? name.substr(0, i) : name);
}
function listFiles(ext) {
    var names = [], items = new Enumerator(fs.GetFolder(root).Files);
    for (; !items.atEnd(); items.moveNext()) {
        var name = String(items.item().Name);
        if (extension(name) == ext) names.push(name);
    }
    names.sort(compareNames);
    return names;
}
function formatBytes(n) {
    if (n >= 1048576) return (n / 1048576).toFixed(1) + " MiB";
    if (n >= 1024) return (n / 1024).toFixed(1) + " KiB";
    return n + " B";
}
// ADO.Read returns VT_ARRAY|VT_UI1. Classic JScript may reject it
// as a VBArray. Keep the binary VARIANT inside COM and request hex text.
function createHexNode() {
    var ids = ["Msxml2.DOMDocument.3.0", "Msxml2.DOMDocument.6.0",
        "Microsoft.XMLDOM"];
    var last = "MSXML is unavailable.";
    for (var i = 0; i < ids.length; i++) {
        try {
            var doc = new ActiveXObject(ids[i]);
            var node = doc.createElement("binary");
            node.dataType = "bin.hex";
            return {doc: doc, node: node};
        } catch (e) {
            last = errorText(e);
        }
    }
    throw new Error("Unable to initialize MSXML: " + last);
}
function openAdoReader(path, size) {
    var stream = null;
    try {
        var bridge = createHexNode();
        stream = new ActiveXObject("ADODB.Stream");
        stream.Type = 1; // adTypeBinary
        stream.Open();
        stream.LoadFromFile(path);
        if (Number(stream.Size) !== size) {
            throw new Error("GRP size changed while opening the file.");
        }
        return {
            name: "ADO / MSXML",
            read: function(n) {
                // Direct COM-to-COM transfer. No VBArray conversion.
                bridge.node.nodeTypedValue = stream.Read(n);
                var hex = String(bridge.node.text).replace(/\s/g, "");
                if (hex.length !== n * 2 || !/^[0-9a-f]*$/i.test(hex)) {
                    throw new Error("Invalid or incomplete binary-to-hex conversion.");
                }
                var result = [], i;
                for (i = 0; i < hex.length; i += 2) {
                    result.push(parseInt(hex.substr(i, 2), 16));
                }
                return result;
            },
            close: function() {
                try { stream.Close(); } catch (ignored) {}
                stream = null;
                bridge = null;
            }
        };
    } catch (e) {
        if (stream !== null) {
            try { stream.Close(); } catch (ignored) {}
        }
        throw e;
    }
}

// Independent fallback using Windows Installer's native Record.ReadStream.
// Mode 3 returns byte pairs directly as UTF-16 code units (no ANSI decoding).
// All GRP index reads are even-sized, so both bytes are preserved.
function openInstallerReader(path, size) {
    var installer = new ActiveXObject("WindowsInstaller.Installer");
    var record = installer.CreateRecord(1);
    try {
        record.SetStream(1, path);
        if (Number(record.DataSize(1)) !== size) {
            throw new Error("GRP size changed while opening the file.");
        }
        return {
            name: "Windows Installer binary stream",
            read: function(n) {
                if (n % 2 !== 0) throw new Error("Unaligned binary read.");
                var data = String(record.ReadStream(1, n, 3));
                if (data.length !== n / 2) {
                    throw new Error("Incomplete Windows Installer binary read.");
                }
                var result = [], i, word;
                for (i = 0; i < data.length; i++) {
                    word = data.charCodeAt(i);
                    result.push(word & 255);
                    result.push((word >>> 8) & 255);
                }
                return result;
            },
            close: function() {
                try { record.ClearData(); } catch (ignored) {}
                record = null;
                installer = null;
            }
        };
    } catch (e) {
        try { record.ClearData(); } catch (ignored) {}
        throw e;
    }
}

function readExact(reader, n) {
    if (n === 0) return [];
    var bytes = reader.read(n);
    if (bytes.length !== n) throw new Error("Incomplete binary read.");
    return bytes;
}
function u32(bytes, i) {
    // Arithmetic, not signed 32-bit bitwise operations.
    return bytes[i] + bytes[i + 1] * 256 +
        bytes[i + 2] * 65536 + bytes[i + 3] * 16777216;
}
function readName(bytes, i) {
    var name = "", j;
    for (j = 0; j < 12 && bytes[i + j] !== 0; j++) {
        name += String.fromCharCode(bytes[i + j]);
    }
    return name;
}

function parseGrp(reader, size) {
    var header = readExact(reader, 16);
    var magic = "", i;
    for (i = 0; i < 12; i++) magic += String.fromCharCode(header[i]);
    if (magic !== "KenSilverman") {
        throw new Error("Invalid signature: not a standard Build GRP.");
    }
    var count = u32(header, 12);
    var directoryEnd = 16 + count * 16;
    if (directoryEnd > size) {
        throw new Error("Truncated GRP index or invalid entry count.");
    }
    if (count > MAX_ENTRIES) {
        throw new Error("Entry count exceeds the safety limit.");
    }

    var entries = [];
    var dataEnd = directoryEnd;
    var remaining = count;
    while (remaining > 0) {
        // Smaller blocks reduce COM conversion and allocation overhead.
        var take = Math.min(remaining, 1024);
        var data = readExact(reader, take * 16);
        for (i = 0; i < data.length; i += 16) {
            var entryName = readName(data, i);
            var entrySize = u32(data, i + 12);
            dataEnd += entrySize;
            if (dataEnd > size) {
                throw new Error("Truncated internal file data: " +
                    displayName(entryName));
            }
            entries.push({name: entryName, size: entrySize});
        }
        remaining -= take;
    }
    return {entries: entries, size: size, extra: size - dataEnd,
        reader: reader.name};
}

function readGrp(name) {
    var path = fs.BuildPath(root, name);
    var size = Number(fs.GetFile(path).Size);
    if (size < 16) throw new Error("File is smaller than the GRP header.");
    if (size > 2147483647) {
        throw new Error("GRP exceeds the 2 GiB reader limit.");
    }

    var backends = [
        {name: "ADO / MSXML", open: openAdoReader},
        {name: "Windows Installer", open: openInstallerReader}
    ];
    var errors = [], i;
    for (i = 0; i < backends.length; i++) {
        var reader = null;
        try {
            reader = backends[i].open(path, size);
            return parseGrp(reader, size);
        } catch (e) {
            // Try both readers even when a backend yields an invalid index:
            // a damaged archive and an incompatible conversion can look alike.
            errors.push(backends[i].name + ": " + errorText(e));
            if (i + 1 < backends.length) {
                out("Primary reader did not validate the GRP. Trying fallback...");
            }
        } finally {
            if (reader !== null) reader.close();
        }
    }
    throw new Error(errors.join("\r\n"));
}

function buildConList(grp, entries, external) {
    var map = {}, list = [], skipped = 0, internalCount = 0, externalCount = 0;
    var i;
    function add(name, isInternal) {
        if (!isSafeName(name)) {
            skipped++;
            return;
        }
        var key = ":" + upper(name);
        var item = map[key];
        if (!item) {
            item = {name: name, internal: false, external: false};
            map[key] = item;
            list.push(item);
        }
        if (isInternal) item.internal = true;
        else {
            item.external = true;
            // Preserve actual disk spelling when both sources share a name.
            item.name = name;
        }
    }
    for (i = 0; i < entries.length; i++) {
        if (extension(entries[i].name) === "CON") {
            internalCount++;
            add(entries[i].name, true);
        }
    }
    for (i = 0; i < external.length; i++) {
        externalCount++;
        add(external[i], false);
    }
    var grpStem = stem(grp);
    list.sort(function(a, b) {
        var am = stem(a.name) === grpStem ? 1 : 0;
        var bm = stem(b.name) === grpStem ? 1 : 0;
        if (am !== bm) return bm - am;
        if (a.internal !== b.internal) return a.internal ? -1 : 1;
        return compareNames(a.name, b.name);
    });
    return {list: list, internalCount: internalCount,
        externalCount: externalCount, skipped: skipped};
}
function sourceLabel(item) {
    if (item.internal && item.external) return "INTERNAL + EXTERNAL";
    if (item.internal) return "INTERNAL";
    return "EXTERNAL";
}
function pageCount(length) {
    return Math.max(1, Math.ceil(length / PAGE_SIZE));
}
function printPageInfo(page, length) {
    out("");
    out("Page " + (page + 1) + "/" + pageCount(length) +
        "  |  Total: " + length);
}
function numericIndex(input, length) {
    if (!/^\d+$/.test(input)) return -1;
    var n = Number(input);
    return n >= 1 && n <= length && Math.floor(n) === n ? n - 1 : -1;
}
function selectGrp() {
    var files = listFiles("GRP"), page = 0;
    while (true) {
        heading("SELECT A GRP");
        out("Folder: " + root);
        if (files.length === 0) {
            out("");
            out("No .GRP files found in this folder.");
            out("Copy your GRP files into the launcher folder.");
        } else {
            out("");
            for (var i = page * PAGE_SIZE;
                i < Math.min(files.length, (page + 1) * PAGE_SIZE); i++) {
                out("  [" + (i + 1) + "] " + displayName(files[i]));
            }
            printPageInfo(page, files.length);
        }
        out("");
        out("  [N] Next page   [P] Previous page");
        out("  [R] Refresh list  [Q] Exit");
        var input = ask("Select a GRP: ");
        var cmd = upper(input);
        if (cmd === "Q" || cmd === "0") return null;
        if (cmd === "R") { files = listFiles("GRP"); page = 0; continue; }
        if (cmd === "N") { page = Math.min(page + 1, pageCount(files.length) - 1); continue; }
        if (cmd === "P") { page = Math.max(page - 1, 0); continue; }
        var index = numericIndex(input, files.length);
        if (index >= 0) {
            var selected = files[index];
            if (!isSafeName(selected)) {
                out("ERROR: Unsupported filename (e.g. a percent sign).");
                pauseMenu();
                continue;
            }
            return selected;
        }
        out("Invalid choice. Enter a number shown in the menu.");
    }
}
function viewContents(grp, info) {
    var page = 0;
    while (true) {
        heading("GRP CONTENTS");
        out("GRP: " + grp);
        var entries = info.entries;
        if (!entries.length) out("This archive is empty.");
        for (var i = page * PAGE_SIZE;
            i < Math.min(entries.length, (page + 1) * PAGE_SIZE); i++) {
            var e = entries[i];
            out("  [" + (i + 1) + "] " + displayName(e.name) +
                "  |  " + formatBytes(e.size) +
                (extension(e.name) === "CON" ? "  [CON]" : ""));
        }
        printPageInfo(page, entries.length);
        out("  [N] Next page   [P] Previous page   [B] Back");
        var cmd = upper(ask("Choice: "));
        if (cmd === "B" || cmd === "Q" || cmd === "") return;
        if (cmd === "N") page = Math.min(page + 1, pageCount(entries.length) - 1);
        else if (cmd === "P") page = Math.max(page - 1, 0);
        else out("Invalid choice.");
    }
}
function selectCon(grp, info) {
    var data = buildConList(grp, info.entries, listFiles("CON"));
    var page = 0;
    while (true) {
        heading("SELECT A CON");
        out("Selected GRP: " + grp + " (" + formatBytes(info.size) + ")");
        out("Files in GRP: " + info.entries.length + "  |  Reader: " + info.reader);
        out("Internal CON files: " + data.internalCount +
            "  |  External CON files in folder: " + data.externalCount);
        if (info.extra > 0) {
            out("WARNING: GRP contains " + info.extra + " extra bytes after the listed file data.");
        }
        if (data.skipped) {
            out("WARNING: " + data.skipped + " CON file(s) with unsupported names.");
        }
        out("");
        var list = data.list;
        if (!list.length) out("No selectable CON files found.");
        for (var i = page * PAGE_SIZE;
            i < Math.min(list.length, (page + 1) * PAGE_SIZE); i++) {
            var item = list[i];
            out("  [" + (i + 1) + "] " + displayName(item.name) +
                "  [" + sourceLabel(item) + "]" +
                (stem(item.name) === stem(grp) ? "  [MATCHES GRP NAME]" : ""));
        }
        printPageInfo(page, list.length);
        out("  [0] Launch without /x (game default)");
        out("  [L] List all files in this GRP");
        out("  [R] Refresh external CON files");
        out("  [N] Next page   [P] Previous page");
        out("  [B] Select another GRP       [Q] Exit");
        var input = ask("Select a CON: ");
        var cmd = upper(input);
        if (cmd === "Q") return {action: "quit"};
        if (cmd === "B") return {action: "back"};
        if (cmd === "0") return {action: "launch", item: null};
        if (cmd === "L") { viewContents(grp, info); continue; }
        if (cmd === "R") {
            data = buildConList(grp, info.entries, listFiles("CON"));
            page = 0;
            continue;
        }
        if (cmd === "N") { page = Math.min(page + 1, pageCount(list.length) - 1); continue; }
        if (cmd === "P") { page = Math.max(page - 1, 0); continue; }
        var index = numericIndex(input, list.length);
        if (index >= 0) return {action: "launch", item: list[index]};
        out("Invalid choice. Enter a number shown in the menu.");
    }
}
function quoteArg(s) {
    // Full argument quoting for Win32 argv parsers (filenames end in .GRP/.CON).
    if (/^[A-Za-z0-9_./-]+$/.test(s)) return s;
    return '"' + s + '"';
}
function getArguments(grp, con) {
    var result = "/allowmods " + quoteArg("/g" + grp);
    if (con !== null) result += " " + quoteArg("/x" + con.name);
    return result;
}
function launch(grp, con, expectedInfo) {
    heading("CONFIRM LAUNCH");
    out("GRP: " + grp);
    if (con !== null) {
        out("CON: " + con.name + " [" + sourceLabel(con) + "]");
        if (con.internal && con.external) {
            out("WARNING: A CON with this name exists in both locations.");
            out("The /x option specifies a name, not a source.");
            out("The game engine determines which source takes priority.");
        }
    } else {
        out("CON: No /x override (game default behavior).");
    }
    var args = getArguments(grp, con);
    out("");
    out("Command:");
    out(EXE + " " + args);
    out("");
    var answer = upper(ask("Launch now? [Y/N] (Q = exit): "));
    if (answer === "Q") return "quit";
    if (answer !== "Y" && answer !== "YES") return "cancel";

    // Check files again, in case they were removed while the menu was open.
    var exePath = fs.BuildPath(root, EXE);
    var grpPath = fs.BuildPath(root, grp);
    if (!fs.FileExists(exePath) || !fs.FileExists(grpPath)) {
        out("ERROR: The game executable or GRP file is missing.");
        pauseMenu();
        return "rescan";
    }
    if (Number(fs.GetFile(grpPath).Size) !== expectedInfo.size) {
        out("ERROR: GRP file size changed. Select the archive again.");
        pauseMenu();
        return "rescan";
    }
    if (con !== null && con.external &&
        !fs.FileExists(fs.BuildPath(root, con.name))) {
        out("ERROR: The selected external CON file no longer exists.");
        pauseMenu();
        return "rescan";
    }
    try {
        shell.CurrentDirectory = root;
        out("Launching ProDuke. The menu returns when the game closes.");
        // Explicit relative path prevents execution of another produke.exe
        // through PATH. No cmd.exe /c and no shell command concatenation.
        var rc = shell.Run(".\\" + EXE + " " + args, 1, true);
        out("ProDuke closed. Exit code: " + rc);
    } catch (e) {
        out("ERROR: Unable to launch ProDuke: " + errorText(e));
    }
    pauseMenu();
    return "done";
}
function main() {
    fs = new ActiveXObject("Scripting.FileSystemObject");
    shell = new ActiveXObject("WScript.Shell");
    root = String(shell.CurrentDirectory);
    if (!fs.FileExists(fs.BuildPath(root, EXE))) {
        heading("ERROR");
        out(EXE + " was not found in this folder:");
        out(root);
        out("Move the launcher into the folder containing the executable.");
        return 1;
    }
    while (true) {
        var grp = selectGrp();
        if (grp === null) return 0;
        var info;
        try {
            out("Reading archive index: " + grp + "...");
            info = readGrp(grp);
        } catch (e) {
            heading("UNABLE TO READ GRP");
            out("File: " + grp);
            out("Reader diagnostics:");
            out(errorText(e));
            out("Check that this is a valid Build GRP and that Windows components are enabled.");
            out("The launcher will not load an archive whose index could not be validated.");
            pauseMenu();
            continue;
        }
        while (true) {
            var choice = selectCon(grp, info);
            if (choice.action === "quit") return 0;
            if (choice.action === "back") break;
            var result = launch(grp, choice.item, info);
            if (result === "quit") return 0;
            if (result !== "cancel") break;
        }
    }
}
var exitCode = 0;
try {
    exitCode = main();
} catch (fatal) {
    out("");
    out("UNEXPECTED ERROR: " + errorText(fatal));
    out("Check that Windows Script Host and its native COM components are enabled.");
    exitCode = 1;
}
WScript.Quit(exitCode);
