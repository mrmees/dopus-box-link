// Directory Opus 13 Script Add-in: Box Shared Link
// Generates/retrieves true Box Shared Links for selected files or folders in Box Drive.
//
// Commands added:
//   BoxCopySharedLink [ACCESS=<default|company|collaborators|open>] [FORCEACCESS] [DIRECT] [OPEN]
//   BoxLinkLogin [RECONFIGURE]
//   BoxLinkClearCache

var ACCESS_CHOICES = ["default", "company", "collaborators", "open"];

function OnInit(initData) {
    initData.name = "Box Shared Link";
    initData.desc = "Creates or retrieves true Box Shared Links for files/folders inside Box Drive.";
    initData.copyright = "";
    initData.version = "1.0.0";
    initData.min_version = "13.0";
    initData.default_enable = true;

    initData.config_desc = DOpus.Create.Map();

    initData.config.helper_script = "%USERPROFILE%\\dopus-box-link\\box-link.ps1";
    initData.config_desc("helper_script") = "Full path to box-link.ps1 helper script.";

    initData.config.box_root = "";
    initData.config_desc("box_root") = "Optional override for local Box Drive root folder (leave blank to auto-detect %USERPROFILE%\\Box).";

    initData.config.default_access = DOpus.Create.Vector(0, "default", "company", "collaborators", "open");
    initData.config_desc("default_access") = "Shared link access level used when creating a new link ('default' uses your Box enterprise/account default). Existing links are reused untouched.";

    initData.config.show_notifications = true;
    initData.config_desc("show_notifications") = "Show a silent Windows notification toast when links are copied.";

    initData.config.debug_log = false;
    initData.config_desc("debug_log") = "Log detailed execution info to the Directory Opus Script Log.";

    var cmdCopy = initData.AddCommand();
    cmdCopy.name = "BoxCopySharedLink";
    cmdCopy.method = "OnBoxCopySharedLink";
    cmdCopy.desc = "Copy Box Shared Link(s) for selected files/folders inside Box Drive.";
    cmdCopy.label = "Copy Box Shared Link";
    cmdCopy.template = "ACCESS/K,FORCEACCESS/S,DIRECT/S,OPEN/S";

    var cmdLogin = initData.AddCommand();
    cmdLogin.name = "BoxLinkLogin";
    cmdLogin.method = "OnBoxLinkLogin";
    cmdLogin.desc = "Authenticate with Box OAuth 2.0 (opens browser).";
    cmdLogin.label = "Box Link: Log In";
    cmdLogin.template = "RECONFIGURE/S";

    var cmdClear = initData.AddCommand();
    cmdClear.name = "BoxLinkClearCache";
    cmdClear.method = "OnBoxLinkClearCache";
    cmdClear.desc = "Clear cached Box folder IDs.";
    cmdClear.label = "Box Link: Clear Folder Cache";
    cmdClear.template = "";
}

// ---------------------------------------------------------------------------
// ES3-safe JScript helpers
// ---------------------------------------------------------------------------

function trimStr(s) {
    if (s === null || s === undefined) return "";
    return String(s).replace(/^\s+|\s+$/g, "");
}

function stripTrailingBackslashes(p) {
    var s = trimStr(p);
    while (s.length > 3 && s.charAt(s.length - 1) === "\\") {
        s = s.substring(0, s.length - 1);
    }
    return s;
}

function quoteArg(s) {
    return "\"" + String(s).replace(/"/g, "\\\"") + "\"";
}

function psSingleQuote(s) {
    return "'" + String(s).replace(/'/g, "''") + "'";
}

function debugLog(msg) {
    if (Script.config.debug_log) {
        DOpus.Output("[BoxLink] " + msg);
    }
}

function getConfiguredAccess() {
    var val = Script.config.default_access;
    if (typeof val === "number") {
        if (val >= 0 && val < ACCESS_CHOICES.length) {
            return ACCESS_CHOICES[val];
        }
        return "default";
    }
    var s = trimStr(val).toLowerCase();
    for (var i = 0; i < ACCESS_CHOICES.length; i++) {
        if (ACCESS_CHOICES[i] === s) return s;
    }
    return "default";
}

function getHelperScriptPath() {
    var shell = new ActiveXObject("WScript.Shell");
    var raw = trimStr(Script.config.helper_script);
    if (raw === "") return "";
    return shell.ExpandEnvironmentStrings(raw);
}

function writeUtf8File(filePath, text) {
    var fsu = DOpus.FSUtil();
    var st = DOpus.Create.StringTools();
    var blob = st.Encode(text, "utf-8");
    var f = fsu.OpenFile(filePath, "w");
    if (f.error != 0) {
        throw new Error("Could not open temp file for writing: " + filePath + " (error " + f.error + ")");
    }
    f.Write(blob);
    f.Close();
}

function readUtf8File(filePath) {
    var fsu = DOpus.FSUtil();
    if (!fsu.Exists(filePath)) return "";
    var f = fsu.OpenFile(filePath, "r");
    if (f.error != 0) return "";
    var blob = f.Read();
    f.Close();
    if (!blob || blob.size == 0) return "";
    var st = DOpus.Create.StringTools();
    return st.Decode(blob, "utf-8");
}

function parseSimpleOutput(text) {
    var map = {};
    if (!text) return map;
    var lines = text.split(/\r?\n/);
    for (var i = 0; i < lines.length; i++) {
        var line = lines[i];
        var eq = line.indexOf("=");
        if (eq > 0) {
            var k = line.substring(0, eq);
            var v = line.substring(eq + 1);
            map[k] = v;
        }
    }
    return map;
}

function showMessageDialog(scriptCmdData, title, message, buttons, icon) {
    var dlg = scriptCmdData.func.Dlg();
    dlg.title = title;
    dlg.message = message;
    dlg.buttons = buttons || "OK";
    dlg.icon = icon || "info";
    return dlg.Show();
}

function notifyUser(title, message) {
    if (Script.config.show_notifications) {
        DOpus.Notify(title, message, "n");
    }
}

function launchInteractiveLogin(helperPath, reconfigure) {
    var shell = new ActiveXObject("WScript.Shell");
    var extra = reconfigure ? " -Reconfigure" : "";
    var psCommand = "& " + psSingleQuote(helperPath) + " -Login" + extra +
        "; Write-Host ''; Read-Host 'Press Enter to close this window'";
    var cmd = "powershell.exe -NoProfile -ExecutionPolicy Bypass -Command " + quoteArg(psCommand);
    debugLog("Launching interactive login: " + cmd);
    shell.Run(cmd, 1, true);
}

// ---------------------------------------------------------------------------
// Command handlers
// ---------------------------------------------------------------------------

function OnBoxLinkLogin(scriptCmdData) {
    var helperPath = getHelperScriptPath();
    var fsu = DOpus.FSUtil();
    if (!helperPath || !fsu.Exists(helperPath)) {
        showMessageDialog(
            scriptCmdData,
            "Box Shared Link",
            "Helper script not found:\n" + helperPath + "\n\nUpdate 'helper_script' in Settings > Scripts > Box Shared Link > Configure.",
            "OK",
            "error"
        );
        return;
    }

    var reconfigure = false;
    if (scriptCmdData.func.args.got_arg.RECONFIGURE) {
        reconfigure = true;
    }
    launchInteractiveLogin(helperPath, reconfigure);
}

function OnBoxLinkClearCache(scriptCmdData) {
    var helperPath = getHelperScriptPath();
    var fsu = DOpus.FSUtil();
    if (!helperPath || !fsu.Exists(helperPath)) {
        showMessageDialog(scriptCmdData, "Box Shared Link", "Helper script not found:\n" + helperPath, "OK", "error");
        return;
    }

    var shell = new ActiveXObject("WScript.Shell");
    var cmd = "powershell.exe -NoProfile -NonInteractive -ExecutionPolicy Bypass -WindowStyle Hidden -File " +
        quoteArg(helperPath) + " -ClearCache";
    var exitCode = shell.Run(cmd, 0, true);
    if (exitCode == 0) {
        notifyUser("Box Shared Link", "Cleared Box folder cache.");
        DOpus.Output("[BoxLink] Cleared Box folder cache.");
    } else {
        showMessageDialog(scriptCmdData, "Box Shared Link", "Failed to clear folder cache (exit code " + exitCode + ").", "OK", "error");
    }
}

function OnBoxCopySharedLink(scriptCmdData) {
    var helperPath = getHelperScriptPath();
    var fsu = DOpus.FSUtil();

    if (!helperPath || !fsu.Exists(helperPath)) {
        showMessageDialog(
            scriptCmdData,
            "Box Shared Link",
            "Helper script not found:\n" + helperPath + "\n\nUpdate 'helper_script' in Settings > Scripts > Box Shared Link > Configure.",
            "OK",
            "error"
        );
        return;
    }

    // Collect selected items; fall back to current folder if nothing is selected
    var selectedPaths = [];
    var files = scriptCmdData.func.command.files;
    if (files && files.count > 0) {
        var e = new Enumerator(files);
        while (!e.atEnd()) {
            var item = e.item();
            var rp = stripTrailingBackslashes(String(item.realpath));
            if (rp !== "") {
                selectedPaths.push(rp);
            }
            e.moveNext();
        }
    } else if (scriptCmdData.func.sourcetab && scriptCmdData.func.sourcetab.path) {
        var curPath = stripTrailingBackslashes(String(scriptCmdData.func.sourcetab.path));
        if (curPath !== "") {
            selectedPaths.push(curPath);
        }
    }

    if (selectedPaths.length == 0) {
        notifyUser("Box Shared Link", "No file or folder selected.");
        return;
    }

    // Parse command arguments
    var args = scriptCmdData.func.args;
    var access = getConfiguredAccess();
    if (args.got_arg.ACCESS) {
        var argAccess = trimStr(args.ACCESS).toLowerCase();
        if (argAccess !== "") access = argAccess;
    }
    var forceAccess = args.got_arg.FORCEACCESS ? true : false;
    var directOnly = args.got_arg.DIRECT ? true : false;
    var openBrowser = args.got_arg.OPEN ? true : false;

    var fso = new ActiveXObject("Scripting.FileSystemObject");
    var shell = new ActiveXObject("WScript.Shell");
    var tempDir = fso.GetSpecialFolder(2).Path;
    var inFile = tempDir + "\\dopus_box_in_" + fso.GetTempName();
    var outFile = tempDir + "\\dopus_box_out_" + fso.GetTempName();

    var boxRoot = stripTrailingBackslashes(shell.ExpandEnvironmentStrings(trimStr(Script.config.box_root)));

    var resultText = "";
    var exitCode = -1;

    try {
        writeUtf8File(inFile, selectedPaths.join("\r\n"));

        var cmd = "powershell.exe -NoProfile -NonInteractive -ExecutionPolicy Bypass -WindowStyle Hidden" +
            " -File " + quoteArg(helperPath) +
            " -InputFile " + quoteArg(inFile) +
            " -SimpleOutputFile " + quoteArg(outFile) +
            " -Access " + quoteArg(access);

        if (boxRoot !== "") {
            cmd += " -BoxRoot " + quoteArg(boxRoot);
        }
        if (forceAccess) {
            cmd += " -ForceAccess";
        }
        if (directOnly) {
            cmd += " -Direct";
        }

        debugLog("Running: " + cmd);
        exitCode = shell.Run(cmd, 0, true);
        debugLog("Exit code: " + exitCode);

        resultText = readUtf8File(outFile);
    } finally {
        try { if (fso.FileExists(inFile)) fso.DeleteFile(inFile, true); } catch (ignore1) {}
        try { if (fso.FileExists(outFile)) fso.DeleteFile(outFile, true); } catch (ignore2) {}
    }

    var parsed = parseSimpleOutput(resultText);

    if (parsed["NEEDS_LOGIN"] === "1" || exitCode == 2) {
        var errDetail = parsed["ERROR"] ? ("\n\nDetails: " + parsed["ERROR"]) : "";
        var choice = showMessageDialog(
            scriptCmdData,
            "Box Shared Link - Login Required",
            "You need to sign in to Box before generating shared links." + errDetail + "\n\nOpen the Box login window now?",
            "Log In|Cancel",
            "question"
        );
        if (choice == 1) {
            launchInteractiveLogin(helperPath, false);
        }
        return;
    }

    var count = parseInt(parsed["COUNT"] || "0", 10);
    var urls = [];
    var names = [];
    var errors = [];
    var createdCount = 0;

    for (var i = 0; i < count; i++) {
        var u = trimStr(parsed["ITEM_" + i + "_URL"]);
        var n = trimStr(parsed["ITEM_" + i + "_NAME"]);
        var eMsg = trimStr(parsed["ITEM_" + i + "_ERROR"]);
        var wasCreated = (parsed["ITEM_" + i + "_CREATED"] === "1");

        if (u !== "") {
            urls.push(u);
            names.push(n);
            if (wasCreated) createdCount++;
            DOpus.Output("[BoxLink] " + n + " -> " + u + (wasCreated ? " (created)" : " (existing)"));
        }
        if (eMsg !== "") {
            errors.push((n !== "" ? (n + ": ") : "") + eMsg);
            DOpus.Output("[BoxLink] ERROR " + (n !== "" ? (n + ": ") : "") + eMsg);
        }
    }

    if (urls.length > 0) {
        DOpus.SetClip(urls.join("\r\n"));

        if (openBrowser) {
            for (var j = 0; j < urls.length; j++) {
                shell.Run(quoteArg(urls[j]), 1, false);
            }
        }

        if (errors.length == 0) {
            if (urls.length == 1) {
                var verb = directOnly ? "Direct URL copied" : (createdCount > 0 ? "Created & copied" : "Copied existing link");
                notifyUser("Box Shared Link", verb + " for " + names[0] + "\n" + urls[0]);
            } else {
                notifyUser("Box Shared Link", "Copied " + urls.length + " Box links to clipboard.");
            }
        } else {
            showMessageDialog(
                scriptCmdData,
                "Box Shared Link (Partial Success)",
                "Copied " + urls.length + " link(s) to clipboard, but " + errors.length + " item(s) failed:\n\n" + errors.join("\n"),
                "OK",
                "warning"
            );
        }
        return;
    }

    var fatalMsg = parsed["ERROR"] || (errors.length > 0 ? errors.join("\n") : "Unknown error (exit code " + exitCode + "). Check the Script Log.");
    DOpus.Output("[BoxLink] FAILED: " + fatalMsg);
    showMessageDialog(scriptCmdData, "Box Shared Link - Error", fatalMsg, "OK", "error");
}
