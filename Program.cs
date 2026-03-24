/* ============================================================================
 *  ███████╗██╗███████╗████████╗██╗      ██████╗  ██████╗ 
 *  ██╔════╝██║██╔════╝╚══██╔══╝██║     ██╔═══██╗██╔════╝ 
 *  ███████╗██║█████╗     ██║   ██║     ██║   ██║██║  ███╗
 *  ╚════██║██║██╔══╝     ██║   ██║     ██║   ██║██║   ██║
 *  ███████║██║██║        ██║   ███████╗╚██████╔╝╚██████╔╝
 *  ╚══════╝╚═╝╚═╝        ╚═╝   ╚══════╝ ╚═════╝  ╚═════╝ 
 * ============================================================================
 *  SIFTLOG CATHEDRAL  —  THE "VIBEATRONIC" MASTER BUILD
 * ============================================================================
 *  LEAD ARCHITECT   : Paul Gydos  (paul@gydos.org)
 *  SILICON PEER     : Gemini  (Google DeepMind) — Original co-architect
 *  SILICON PEER     : Claude  (Anthropic) — Revision architect
 * ----------------------------------------------------------------------------
 *  REVISION HISTORY (add a line each time you save a new version)
 *  v0.1 – Initial Cathedral build with Gemini. Core parsing, console UI, Pinggy stub.
 *  v0.2 – Claude revision: Tunnel fix, folder preview, Google OAuth scaffold,
 *          versioning hook, extended comments, build discipline guide.
 *  TODO: Run `git tag v0.2` after pasting this in and confirming it builds. (done y2026m03d23)
 * ============================================================================
 *  [ MISSION STATEMENT & UTILITY ]
 *  Siftlog Cathedral is about easily viewing and reading what you have composed
 *  and collected across various folders, local drives, and eventually Google Docs.
 *  It takes your personal .txt, .vim, .md, .rtf, .pdf, .doc,.docx documents, and 
 *  Google Docs and presents them in a uniform, reverse-chronological blog format. 
 *  It allows you to see your composite digital life in one stream, with the ability to
 *  break out into individual documents via hyperlinks. Also remote viewing on a browser
 *  on another device of the finished product should be implemented.
 * ============================================================================
 *  [ UNDERLYING TECHNOLOGIES & DEPENDENCIES ]
 *  - Runtime        : .NET 10.0-windows (enables Windows Forms dialogs; Windows only)
 *  - Server         : ASP.NET Core Kestrel (lightweight embedded web server)
 *  - Markdig        : v0.40.0   — Parses Markdown (.md) into beautiful HTML
 *  - OpenMcdf       : v2.3.1    — Reads legacy binary .doc (Microsoft Compound File)
 *  - DocumentFormat : v3.5.1    — Microsoft's official Open XML SDK for .docx
 *  - PdfPig         : v0.1.10   — High-fidelity PDF text extraction
 *  - RtfPipe        : v2.0.7677 — Translates Rich Text Format into web-safe HTML
 *  - Google.Apis.Drive.v3 (PENDING) — Google Drive OAuth file access
 *  - Google.Apis.Auth (PENDING)     — Google OAuth2 credential management
 *  - SSH / Pinggy   : Reverse-tunnel to expose local server globally (free tier)
 *  - SSH / localhost.run : Fallback reverse-tunnel (no account required)
 *  - Git (optional) : Snapshot versioning via console 'V' command
 * ============================================================================
 *  [ BUILD AUDIT — THE EXACT CLI SEQUENCE FROM SCRATCH ]
 *  If you ever need to rebuild this project from zero:
 *  > dotnet new web                                    ← creates the scaffold
 *  > dotnet add package DocumentFormat.OpenXml         ← .docx support
 *  > dotnet add package Markdig                        ← .md support
 *  > dotnet add package OpenMcdf                       ← .doc support
 *  > dotnet add package PdfPig                         ← .pdf support
 *  > dotnet add package RtfPipe                        ← .rtf support
 *  (Google Drive packages — add when OAuth section is activated):
 *  > dotnet add package Google.Apis.Drive.v3
 *  > dotnet add package Google.Apis.Auth
 * ============================================================================
 *  [ BUILD DISCIPLINE GUIDE — WHEN TO RUN WHAT ]
 *  This is one of the most confusing parts of .NET for newcomers. Here is the
 *  definitive rule set so you stop guessing:
 *
 *  `dotnet run`
 *    → Your daily driver. Builds incrementally and starts the server.
 *      Only rebuilds what changed. Use this 95% of the time.
 *
 *  `dotnet build`
 *    → Compiles without running. Use this to check for errors after a big
 *      paste without actually starting the server.
 *
 *  `dotnet restore`
 *    → Fetches NuGet packages from the internet. Run this ONLY after you:
 *      (a) add a new <PackageReference> to the .csproj file, OR
 *      (b) clone the project onto a new machine for the first time.
 *      Running it when not needed is harmless but wastes time.
 *
 *  `dotnet clean`
 *    → Deletes the /bin and /obj build artifact folders. Run this ONLY when:
 *      (a) You get a "file is in use by another process" error on startup.
 *      (b) You suspect stale compiled code is masking a real bug.
 *      (c) After a failed mid-compile crash leaves temp files around.
 *      After `dotnet clean`, the next `dotnet run` will do a full rebuild
 *      (slower than normal — this is expected).
 *
 *  Recommended troubleshooting sequence if something is broken:
 *    dotnet clean → dotnet restore → dotnet build → dotnet run
 * ============================================================================
 *  [ PENDING ENHANCEMENTS & ROADMAP ]
 *  (Team ideas — do NOT delete these; they are the product backlog)
 *  - FEATURE: "Search Bar" at the top of the Cathedral to filter by keywords.
 *  - FEATURE: "Metadata Footer" on cards showing File Size (KB) and Word Count.
 *  - FEATURE: "Auto-Launch Gateway" to email the tunnel link on startup.
 *  - FEATURE: "QR Code Generator" in the console so phones can scan the tunnel URL.
 *  - FEATURE: "Folder Preview Before Add" — list files in a folder before committing.
 *              STATUS: Restored in this revision as a console preview step. ✓
 *  - FEATURE: Google Drive / Google Docs integration via OAuth2.
 *              STATUS: Scaffold and guided setup added in this revision. ✓
 *  - FEATURE: Versioning snapshot via 'V' key in console (Git commit with timestamp).
 *              STATUS: Added in this revision. ✓
 *  - FEATURE: Agentic auto-build loop (Claude Code or PowerShell watcher).
 *              STATUS: See Watch.ps1 companion script delivered alongside this file.
 * ============================================================================
 */

// ============================================================================
// USING DIRECTIVES — Why each namespace is here
// ============================================================================
using System;                                // Console, Environment, AppDomain
using System.IO;                             // File, Directory, Path, Stream
using System.Text;                           // Encoding (UTF-8 for console art)
using System.Linq;                           // .Where(), .Select(), .Any(), .Distinct()
using System.Web;                            // HttpUtility.HtmlEncode / UrlEncode
using System.Text.Json;                      // Save/load settings as JSON
using System.Diagnostics;                    // Process.Start() for SSH and browser
using System.Threading;                      // Thread for STA COM dialog interop
using System.Threading.Tasks;                // async/await throughout
using System.Collections.Generic;            // List<T>
using System.Net;                            // Dns.GetHostEntry
using System.Net.Sockets;                    // AddressFamily.InterNetwork
using System.Text.RegularExpressions;        // Regex for URL parsing from tunnel output
using Microsoft.AspNetCore.Builder;          // WebApplication (Kestrel host)
using Microsoft.AspNetCore.Hosting;          // UseKestrel / ListenAnyIP
using Microsoft.AspNetCore.Http;             // HttpContext, QueryString
using Microsoft.Extensions.Hosting;          // IHost.StartAsync / WaitForShutdownAsync
using Microsoft.Extensions.Logging;          // SetMinimumLevel — suppress Kestrel noise
using System.Windows.Forms;                  // FolderBrowserDialog (requires net10.0-windows)
using Markdig;                               // Markdown.ToHtml()
using DocumentFormat.OpenXml.Packaging;      // WordprocessingDocument (.docx)
using UglyToad.PdfPig;                       // PdfDocument (.pdf)
using OpenMcdf;                              // CompoundFile (.doc)

// ============================================================================
// NOTE ON GOOGLE DRIVE IMPORTS (ACTIVATE WHEN OAUTH IS READY)
// ============================================================================
// Once you run `dotnet add package Google.Apis.Drive.v3` and
// `dotnet add package Google.Apis.Auth`, uncomment these two lines:
// using Google.Apis.Auth.OAuth2;
// using Google.Apis.Drive.v3;
// using Google.Apis.Services;
// ============================================================================

namespace Siftlog
{
    class Program
    {
        // ====================================================================
        // GLOBAL SYSTEM STATE
        // These static fields are the "memory" of the application while it runs.
        // Because this is a single-file console + web hybrid, we use statics
        // rather than dependency injection for simplicity. If this grows into
        // a multi-project solution, migrate these into a singleton service class.
        // ====================================================================

        // The list of folders the user has chosen as content sources.
        // Persisted to siftlog_settings.json between sessions.
        private static List<string> TargetDirectories = new();

        // The JSON file that remembers folder paths across restarts.
        // Placed next to the .exe in the build output directory.
        private static readonly string SettingsFile =
            Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "siftlog_settings.json");

        // The public URL produced by the SSH tunnel (Pinggy or localhost.run).
        // Updated asynchronously by the tunnel daemon; starts as a placeholder.
        private static string TunnelUrl = "Awaiting Ignition...";

        // Timestamp of the last time the Cathedral was rendered.
        private static string LastSiftedTime = "Pending...";

        // Flag used to coordinate the console spinner with the rendering thread.
        private static bool IsProcessing = false;

        // True once SSH keys exist on disk or have just been generated.
        private static bool TunnelHandshakeComplete = false;

        // Path to the Google OAuth credentials file (downloaded from GCP console).
        // The user must place this file in the project root directory.
        private static readonly string GoogleCredentialsFile =
            Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "credentials.json");

        // True once the user has successfully authorized Google Drive access.
        // The token is cached in ~/.config/Siftlog/Google.Apis.Auth.OAuth2.Responses
        private static bool GoogleDriveAuthorized = false;

        // ====================================================================
        // ENTRY POINT
        // [STAThread] is REQUIRED — Windows Forms dialogs (FolderBrowserDialog)
        // must run on a Single-Threaded Apartment COM thread. Without this
        // attribute the folder picker will silently fail or throw an exception.
        // ====================================================================
        [STAThread]
        static async Task Main(string[] args)
        {
            // Tell the console to accept Unicode/UTF-8 so our box-drawing
            // characters and arrows render correctly on all Windows terminals.
            Console.OutputEncoding = Encoding.UTF8;

            // Initialize Windows Forms subsystem — required before any dialog usage.
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);

            // ----------------------------------------------------------------
            // STARTUP CHECKS
            // Run quick file-system checks before showing the UI.
            // These are fast synchronous checks — no network calls here.
            // ----------------------------------------------------------------
            CheckTunnelStatus();         // Does ~/.ssh/id_ed25519 exist?
            CheckGoogleDriveStatus();    // Does credentials.json + a token exist?

            // ----------------------------------------------------------------
            // DATA PERSISTENCE: Reload folder list from last session
            // ----------------------------------------------------------------
            // siftlog_settings.json is a simple JSON array of strings, e.g.:
            //   ["C:\\Users\\wyahr\\Documents", "C:\\Users\\wyahr\\Downloads"]
            // We load it silently — if it's missing or corrupted, we start fresh.
            if (File.Exists(SettingsFile))
            {
                try
                {
                    var json = File.ReadAllText(SettingsFile);
                    var paths = JsonSerializer.Deserialize<List<string>>(json);
                    if (paths != null) TargetDirectories.AddRange(paths.Distinct());
                }
                catch
                {
                    // Silent fail. A corrupt settings file is not fatal.
                    // The user simply starts with an empty folder list.
                }
            }

            // ----------------------------------------------------------------
            // MISSION CONTROL INTERFACE: THE MAIN INTERACTIVE CONSOLE LOOP
            // ----------------------------------------------------------------
            // This loop runs BEFORE the web server starts. It gives the user
            // a chance to configure folders, set up the tunnel, authorize Google,
            // and snapshot the code — all before hitting [ENTER] to launch.
            // ----------------------------------------------------------------
            bool launch = false;
            while (!launch)
            {
                // Redraws the full dashboard on every loop iteration so any
                // state changes (new folder added, tunnel handshake done) are
                // immediately reflected without needing a separate refresh step.
                PrintDashboard();

                // ---- SECTION 1: ACTIVE SEDIMENT SOURCES -------------------
                Console.ForegroundColor = ConsoleColor.Yellow;
                Console.WriteLine("\n  [ ACTIVE SEDIMENT SOURCES ]");
                Console.ResetColor();

                if (!TargetDirectories.Any())
                {
                    Console.ForegroundColor = ConsoleColor.DarkGray;
                    Console.WriteLine("  > List is empty. Siftlog requires raw materials. Press 'A' to map a folder.");
                    Console.ResetColor();
                }
                else
                {
                    for (int i = 0; i < TargetDirectories.Count; i++)
                        Console.WriteLine($"  [{i + 1}] {TargetDirectories[i]}");
                }

                // ---- SECTION 2: TUNNEL STATUS -----------------------------
                Console.ForegroundColor = ConsoleColor.Magenta;
                Console.WriteLine("\n  [ TUNNELING STATUS ]");
                Console.ResetColor();

                if (TunnelHandshakeComplete)
                {
                    Console.ForegroundColor = ConsoleColor.Green;
                    Console.WriteLine("  > Handshake Prime: SSH Keys generated. Gateway is ready for ignition.");
                    Console.ResetColor();
                }
                else
                {
                    Console.ForegroundColor = ConsoleColor.DarkRed;
                    Console.WriteLine("  > Handshake Missing: Press 'T' to generate credentials for global access.");
                    Console.ResetColor();
                }

                // ---- SECTION 3: GOOGLE DRIVE STATUS -----------------------
                Console.ForegroundColor = ConsoleColor.Blue;
                Console.WriteLine("\n  [ GOOGLE DRIVE STATUS ]");
                Console.ResetColor();

                if (GoogleDriveAuthorized)
                {
                    Console.ForegroundColor = ConsoleColor.Green;
                    Console.WriteLine("  > Authorized: Google Drive access is active.");
                    Console.ResetColor();
                }
                else if (File.Exists(GoogleCredentialsFile))
                {
                    Console.ForegroundColor = ConsoleColor.Yellow;
                    Console.WriteLine("  > credentials.json found. Press 'G' to complete OAuth authorization.");
                    Console.ResetColor();
                }
                else
                {
                    Console.ForegroundColor = ConsoleColor.DarkGray;
                    Console.WriteLine("  > Not configured. Press 'G' for step-by-step Google Drive setup.");
                    Console.ResetColor();
                }

                // ---- MAIN MENU --------------------------------------------
                Console.WriteLine();
                Console.ForegroundColor = ConsoleColor.White;
                Console.WriteLine("  ─────────────────────────────────────────────────────────");
                Console.WriteLine("  [A] Add Folder    [R] Remove Index    [C] Clear All");
                Console.WriteLine("  [T] Setup Tunnel  [G] Google Drive    [V] Snapshot (Git)");
                Console.WriteLine("  [ENTER] Ignite the Cathedral");
                Console.WriteLine("  ─────────────────────────────────────────────────────────");
                Console.ResetColor();
                Console.Write("\n  Awaiting Command: ");

                var key = Console.ReadKey(true).Key;

                // ---- COMMAND: Add Folder ----------------------------------
                // ENHANCEMENT: Now shows a PREVIEW of the folder's contents in
                // the console before asking you to confirm adding it. This restores
                // the "see before you commit" behavior that was lost in a prior revision.
                if (key == ConsoleKey.A)
                {
                    string? picked = GetFolderViaPicker();
                    if (!string.IsNullOrEmpty(picked))
                    {
                        // Show what's inside before adding it.
                        Console.WriteLine($"\n  Folder selected: {picked}");
                        Console.WriteLine("  ─── CONTENTS PREVIEW ─────────────────────────────────");
                        PreviewFolderContents(picked);
                        Console.WriteLine("  ───────────────────────────────────────────────────────");
                        Console.Write("  Add this folder to the Cathedral? [Y/N]: ");
                        var confirm = Console.ReadKey(true).Key;
                        Console.WriteLine();
                        if (confirm == ConsoleKey.Y)
                        {
                            if (!TargetDirectories.Contains(picked, StringComparer.OrdinalIgnoreCase))
                            {
                                TargetDirectories.Add(picked);
                                SaveSettings();
                                Console.ForegroundColor = ConsoleColor.Green;
                                Console.WriteLine("  > Folder added to sediment index.");
                                Console.ResetColor();
                            }
                            else
                            {
                                Console.ForegroundColor = ConsoleColor.Yellow;
                                Console.WriteLine("  > Folder is already in the index. Skipping.");
                                Console.ResetColor();
                            }
                        }
                        else
                        {
                            Console.ForegroundColor = ConsoleColor.DarkGray;
                            Console.WriteLine("  > Folder not added. Returning to dashboard.");
                            Console.ResetColor();
                        }
                        Thread.Sleep(800); // Give the user a moment to read the message.
                    }
                }

                // ---- COMMAND: Remove Index --------------------------------
                else if (key == ConsoleKey.R)
                {
                    Console.Write("\n  Enter index number to remove: ");
                    var line = Console.ReadLine();
                    if (int.TryParse(line, out int idx) && idx >= 1 && idx <= TargetDirectories.Count)
                    {
                        string removed = TargetDirectories[idx - 1];
                        TargetDirectories.RemoveAt(idx - 1);
                        SaveSettings();
                        Console.ForegroundColor = ConsoleColor.Yellow;
                        Console.WriteLine($"  > Removed: {removed}");
                        Console.ResetColor();
                        Thread.Sleep(600);
                    }
                    else
                    {
                        Console.WriteLine("  > Invalid index. Nothing removed.");
                        Thread.Sleep(600);
                    }
                }

                // ---- COMMAND: Clear All ----------------------------------
                else if (key == ConsoleKey.C)
                {
                    Console.Write("\n  Clear ALL sediment sources? This cannot be undone. [Y/N]: ");
                    var confirm = Console.ReadKey(true).Key;
                    Console.WriteLine();
                    if (confirm == ConsoleKey.Y)
                    {
                        TargetDirectories.Clear();
                        SaveSettings();
                        Console.ForegroundColor = ConsoleColor.DarkRed;
                        Console.WriteLine("  > All sources cleared.");
                        Console.ResetColor();
                        Thread.Sleep(600);
                    }
                }

                // ---- COMMAND: Tunnel Setup --------------------------------
                else if (key == ConsoleKey.T)
                {
                    SetupTunnelHandshake();
                }

                // ---- COMMAND: Google Drive Setup -------------------------
                else if (key == ConsoleKey.G)
                {
                    // This is the guided Google OAuth setup flow.
                    // The actual API calls are stubbed until the NuGet packages
                    // are added. The setup guide prints inline so nothing is lost.
                    await RunGoogleDriveSetup();
                }

                // ---- COMMAND: Version Snapshot (Git) ---------------------
                // Creates a git commit with an auto-generated timestamp message.
                // Before this works, you must run `git init` once in C:\siftlog_g\siftlog_g
                // and `git add .` to stage the initial files. After that, 'V' handles it.
                else if (key == ConsoleKey.V)
                {
                    TakeVersionSnapshot();
                }

                // ---- COMMAND: Ignite (Launch Web Server) ----------------
                else if (key == ConsoleKey.Enter)
                {
                    if (TargetDirectories.Any())
                    {
                        launch = true;
                    }
                    else
                    {
                        Console.ForegroundColor = ConsoleColor.DarkRed;
                        Console.WriteLine("\n  > The Cathedral needs at least one Sediment Source. Press 'A' to add a folder.");
                        Console.ResetColor();
                        Thread.Sleep(1200);
                    }
                }
            }

            // ----------------------------------------------------------------
            // BACKGROUND SERVICES IGNITION
            // Start the SSH tunnel in a fire-and-forget Task so it doesn't
            // block the web server startup. The tunnel daemon updates TunnelUrl
            // asynchronously; the web page will reflect the URL on next refresh.
            // ----------------------------------------------------------------
            if (TunnelHandshakeComplete)
            {
                _ = Task.Run(() => StartSshTunnel());
            }

            // ----------------------------------------------------------------
            // WEB SERVER (KESTREL) CONFIGURATION
            // WebApplication.CreateBuilder sets up ASP.NET Core's Kestrel server.
            // We configure it minimally — just logging suppression and port binding.
            // ----------------------------------------------------------------
            var builder = WebApplication.CreateBuilder(args);

            // SILENCE KESTREL INFO LOGS: Kestrel normally prints every HTTP
            // request to stdout. This drowns out our SSH tunnel output and
            // spinner. We raise the minimum level to Warning so only actual
            // errors appear. Set to LogLevel.Information if you need to debug
            // routing issues.
            builder.Logging.SetMinimumLevel(LogLevel.Warning);

            // LISTEN ON 0.0.0.0: This binds to ALL network interfaces, making
            // the server accessible at both http://localhost:5000 AND at your
            // local Wi-Fi IP (e.g., http://192.168.x.x:5000) simultaneously.
            builder.WebHost.UseKestrel(opts => opts.ListenAnyIP(5000));

            var app = builder.Build();

            // ----------------------------------------------------------------
            // ROUTE: THE MAIN CATHEDRAL (Blog Feed)
            // GET / → Scans all source folders, renders all documents as cards.
            // ----------------------------------------------------------------
            app.MapGet("/", async (context) =>
            {
                IsProcessing = true;
                LastSiftedTime = DateTime.Now.ToString("dddd, MMM dd yyyy @ HH:mm:ss tt");

                // Spin up the console spinner in a background thread for visual feedback.
                _ = Task.Run(() => RunVisualSpinner());

                try
                {
                    string html = GenerateCathedralUI(TargetDirectories);
                    context.Response.ContentType = "text/html; charset=utf-8";
                    await context.Response.WriteAsync(html);
                }
                catch (Exception ex)
                {
                    // If something goes wrong during rendering, show a helpful error page
                    // rather than a generic 500. This makes debugging much faster.
                    await context.Response.WriteAsync(
                        $"<div style='color:red;font-family:monospace;padding:40px;'>" +
                        $"<h2>⚠ Cathedral Engine Error</h2><pre>{ex}</pre></div>");
                }
                finally
                {
                    IsProcessing = false;
                }
            });

            // ----------------------------------------------------------------
            // ROUTE: THE READING ROOM (Single Document Viewer)
            // GET /view?path=<encoded-file-path> → renders full document content.
            // The `isPreview = false` flag means no 2500-char truncation here.
            // ----------------------------------------------------------------
            app.MapGet("/view", async (context) =>
            {
                string? path = context.Request.Query["path"];
                if (string.IsNullOrEmpty(path))
                {
                    context.Response.StatusCode = 400;
                    await context.Response.WriteAsync("<p>Error: No file path provided.</p>");
                    return;
                }

                // Security check: ensure the requested path is within one of
                // the user's registered sediment source directories.
                // This prevents the /view endpoint from being used to read
                // arbitrary files on the machine if the app is ever tunneled.
                bool isRegisteredPath = TargetDirectories.Any(dir =>
                    path.StartsWith(dir, StringComparison.OrdinalIgnoreCase));

                if (!isRegisteredPath)
                {
                    context.Response.StatusCode = 403;
                    await context.Response.WriteAsync(
                        "<div style='color:red;padding:40px;font-family:monospace;'>" +
                        "<h3>403 — Access Denied</h3>" +
                        "<p>That file path is not within a registered Sediment Source.</p></div>");
                    return;
                }

                // Extract the full content (not truncated) and render it.
                string body = ExtractContent(path, isPreview: false);
                context.Response.ContentType = "text/html; charset=utf-8";
                await context.Response.WriteAsync(GenerateViewerUI(path, body));
            });

            // ----------------------------------------------------------------
            // LIFTOFF: Print the live URLs and open the browser
            // ----------------------------------------------------------------
            string localIp = GetLocalIPAddress();
            Console.WriteLine();
            Console.WriteLine("  ═══════════════════════════════════════════════════════════");
            Console.ForegroundColor = ConsoleColor.Green;
            Console.WriteLine($"  [SYSTEM]  : Engine active. Serving from http://localhost:5000");
            Console.WriteLine($"  [NETWORK] : Available on local Wi-Fi at http://{localIp}:5000");
            Console.ResetColor();
            Console.WriteLine("  ═══════════════════════════════════════════════════════════");
            Console.WriteLine("  Press Ctrl+C to shut down the Cathedral.");
            Console.WriteLine();

            await app.StartAsync();

            // Auto-launch the web page in the default Windows browser.
            // UseShellExecute = true is required to let Windows route the URL
            // to the correct browser via its default protocol handler.
            Process.Start(new ProcessStartInfo("http://localhost:5000") { UseShellExecute = true });

            // Block here forever until Ctrl+C is pressed.
            // The web server runs on its own thread pool; this just keeps Main alive.
            await app.WaitForShutdownAsync();
        }

        // ====================================================================
        // FOLDER PREVIEW
        // Shows the relevant files inside a selected folder in the console
        // before the user confirms adding it. This was a feature in an earlier
        // version that got lost — it's now restored as a first-class function.
        // ====================================================================
        private static void PreviewFolderContents(string folderPath)
        {
            // Only list files with extensions the Cathedral can actually read.
            string[] supportedExts = { ".txt", ".md", ".doc", ".docx", ".pdf", ".rtf", ".vim", ".log" };

            try
            {
                // EnumerateFiles with IgnoreInaccessible prevents crashes on
                // system-protected subdirectories (e.g., AppData, Windows).
                var options = new EnumerationOptions
                {
                    IgnoreInaccessible = true,
                    RecurseSubdirectories = false // Top-level only for the preview
                };

                var files = Directory.EnumerateFiles(folderPath, "*.*", options)
                    .Where(f => supportedExts.Contains(
                        Path.GetExtension(f).ToLower()))
                    .Take(15) // Cap at 15 so the console doesn't scroll forever
                    .ToList();

                if (!files.Any())
                {
                    Console.ForegroundColor = ConsoleColor.DarkGray;
                    Console.WriteLine("  (No supported documents found in the top level of this folder)");
                    Console.ResetColor();
                }
                else
                {
                    foreach (var f in files)
                    {
                        string ext = Path.GetExtension(f).ToUpper().PadRight(6);
                        string name = Path.GetFileName(f);
                        string size = "";
                        try { size = $"({new FileInfo(f).Length / 1024}KB)"; } catch { }
                        Console.WriteLine($"  {ext} {name}  {size}");
                    }

                    // If the folder has more than 15 files, let the user know.
                    var totalCount = Directory.EnumerateFiles(folderPath, "*.*", options)
                        .Count(f => supportedExts.Contains(Path.GetExtension(f).ToLower()));
                    if (totalCount > 15)
                        Console.WriteLine($"  ... and {totalCount - 15} more document(s) not shown here.");
                }
            }
            catch (Exception ex)
            {
                Console.ForegroundColor = ConsoleColor.DarkRed;
                Console.WriteLine($"  (Preview failed: {ex.Message})");
                Console.ResetColor();
            }
        }

        // ====================================================================
        // VERSION SNAPSHOT (GIT COMMIT)
        // Commits all current changes to Git with an auto-timestamp message.
        // This is the simplest possible versioning hook — no branch strategy,
        // no push to remote. Just a local snapshot you can always roll back to.
        //
        // FIRST-TIME SETUP (run once in PowerShell from your project directory):
        //   cd C:\siftlog_g\siftlog_g
        //   git init
        //   git add .
        //   git commit -m "Initial commit — Siftlog Cathedral baseline"
        //
        // After that, pressing 'V' in the console will snapshot automatically.
        //
        // FUTURE: Add 'git push origin main' here if you set up a GitHub remote.
        //         Add `git tag v0.X` for semantic versioning milestones.
        // ====================================================================
        private static void TakeVersionSnapshot()
        {
            Console.Clear();
            Console.ForegroundColor = ConsoleColor.Cyan;
            Console.WriteLine("\n  [ SIFTLOG VERSION SNAPSHOT ]");
            Console.ResetColor();

            // Check if git is available and if this is a git repo.
            string projectDir = AppDomain.CurrentDomain.BaseDirectory;

            // Walk up from /bin/debug/net10.0-windows to find the actual project root.
            // The project root is where the .csproj file lives.
            string? gitRoot = FindGitRoot(projectDir);
            if (gitRoot == null)
            {
                Console.ForegroundColor = ConsoleColor.Yellow;
                Console.WriteLine("  > No git repository detected.");
                Console.WriteLine("  > To enable versioning, open PowerShell in your project folder and run:");
                Console.WriteLine("    cd C:\\siftlog_g\\siftlog_g");
                Console.WriteLine("    git init");
                Console.WriteLine("    git add .");
                Console.WriteLine("    git commit -m \"Initial commit\"");
                Console.ResetColor();
            }
            else
            {
                string timestamp = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");
                string message = $"Siftlog Cathedral — auto-snapshot {timestamp}";

                Console.WriteLine($"  > Git root: {gitRoot}");
                Console.WriteLine($"  > Committing: \"{message}\"");

                try
                {
                    // Stage all changes (new files, edits, deletions)
                    RunGitCommand(gitRoot, "add -A");
                    // Commit with timestamp message
                    RunGitCommand(gitRoot, $"commit -m \"{message}\"");

                    Console.ForegroundColor = ConsoleColor.Green;
                    Console.WriteLine("  > Snapshot committed successfully.");
                    Console.ResetColor();

                    // Show the log so the user can see their snapshot history.
                    Console.WriteLine("\n  Recent Snapshots:");
                    RunGitCommandWithOutput(gitRoot, "log --oneline -5");
                }
                catch (Exception ex)
                {
                    Console.ForegroundColor = ConsoleColor.DarkRed;
                    Console.WriteLine($"  > Git commit failed: {ex.Message}");
                    Console.ResetColor();
                }
            }

            Console.WriteLine("\n  Press any key to return to Dashboard...");
            Console.ReadKey();
        }

        // Walks up the directory tree to find the nearest .git folder.
        private static string? FindGitRoot(string startPath)
        {
            var dir = new DirectoryInfo(startPath);
            while (dir != null)
            {
                if (Directory.Exists(Path.Combine(dir.FullName, ".git")))
                    return dir.FullName;
                dir = dir.Parent;
            }
            return null;
        }

        private static void RunGitCommand(string workingDir, string arguments)
        {
            var psi = new ProcessStartInfo("git", arguments)
            {
                WorkingDirectory = workingDir,
                UseShellExecute = false,
                CreateNoWindow = true,
                RedirectStandardOutput = true,
                RedirectStandardError = true
            };
            var p = Process.Start(psi);
            p?.WaitForExit();
        }

        private static void RunGitCommandWithOutput(string workingDir, string arguments)
        {
            var psi = new ProcessStartInfo("git", arguments)
            {
                WorkingDirectory = workingDir,
                UseShellExecute = false,
                CreateNoWindow = false,  // Show output in current console
                RedirectStandardOutput = false
            };
            var p = Process.Start(psi);
            p?.WaitForExit();
        }

        // ====================================================================
        // GOOGLE DRIVE SETUP (GUIDED OAUTH FLOW)
        // This is a full guided setup wizard that walks the user through
        // every step of Google Drive OAuth from scratch. The actual API calls
        // are stubbed and clearly labeled — activating them requires adding
        // two NuGet packages and downloading credentials.json from GCP.
        //
        // WHY STUBBED: The Google.Apis packages are significant (~15MB of deps).
        // We don't want them in the .csproj until the user is ready for them.
        // This approach lets the rest of the app compile cleanly while the
        // setup guide is already fully printed and ready to follow.
        // ====================================================================
        private static async Task RunGoogleDriveSetup()
        {
            Console.Clear();
            Console.ForegroundColor = ConsoleColor.Blue;
            Console.WriteLine(@"
  ╔══════════════════════════════════════════════════════════════╗
  ║            SIFTLOG GOOGLE DRIVE INTEGRATION SETUP            ║
  ╚══════════════════════════════════════════════════════════════╝");
            Console.ResetColor();

            if (GoogleDriveAuthorized)
            {
                Console.ForegroundColor = ConsoleColor.Green;
                Console.WriteLine("  ✓ Google Drive is already authorized for this session.");
                Console.ResetColor();
                Console.WriteLine("\n  Press any key to return...");
                Console.ReadKey();
                return;
            }

            Console.WriteLine("\n  This wizard sets up OAuth2 access to your Google Drive.");
            Console.WriteLine("  You will only need to do this once — the token is saved locally.\n");
            Console.WriteLine("  ── STEP 1: GOOGLE CLOUD PROJECT ─────────────────────────────");
            Console.WriteLine("  1. Open your browser and go to: https://console.cloud.google.com");
            Console.WriteLine("  2. Create a new project called 'Siftlog' (or use an existing one).");
            Console.WriteLine("  3. In the left sidebar: APIs & Services → Library.");
            Console.WriteLine("  4. Search for 'Google Drive API' and click ENABLE.");
            Console.WriteLine();
            Console.WriteLine("  ── STEP 2: OAUTH CREDENTIALS ────────────────────────────────");
            Console.WriteLine("  1. APIs & Services → Credentials → Create Credentials");
            Console.WriteLine("     → OAuth client ID → Application type: Desktop app");
            Console.WriteLine("  2. Name it 'Siftlog Cathedral'. Click Create.");
            Console.WriteLine("  3. Click DOWNLOAD JSON on the credential that appears.");
            Console.WriteLine("  4. Rename the downloaded file to: credentials.json");
            Console.ForegroundColor = ConsoleColor.Yellow;
            Console.WriteLine($"  5. Place it here: {AppDomain.CurrentDomain.BaseDirectory}credentials.json");
            Console.ResetColor();
            Console.WriteLine();
            Console.WriteLine("  ── STEP 3: OAUTH CONSENT SCREEN ─────────────────────────────");
            Console.WriteLine("  1. APIs & Services → OAuth consent screen");
            Console.WriteLine("  2. User type: External → CREATE");
            Console.WriteLine("  3. App name: Siftlog Cathedral, your email as support contact.");
            Console.WriteLine("  4. Add scope: .../auth/drive.readonly (read-only is safest).");
            Console.WriteLine("  5. Add your own email to the 'Test users' list.");
            Console.WriteLine("  6. Click SAVE AND CONTINUE through all steps.");
            Console.WriteLine();
            Console.WriteLine("  ── STEP 4: ADD PACKAGES TO YOUR PROJECT ─────────────────────");
            Console.WriteLine("  Run these commands in PowerShell from your project directory:");
            Console.ForegroundColor = ConsoleColor.Cyan;
            Console.WriteLine("    dotnet add package Google.Apis.Drive.v3");
            Console.WriteLine("    dotnet add package Google.Apis.Auth");
            Console.ResetColor();
            Console.WriteLine();
            Console.WriteLine("  ── STEP 5: ACTIVATE THE CODE ────────────────────────────────");
            Console.WriteLine("  In Program.cs, find the Google Drive using block at the top");
            Console.WriteLine("  and uncomment the three Google.Apis using statements.");
            Console.WriteLine("  Then find AuthenticateGoogleDriveAsync() below and uncomment");
            Console.WriteLine("  the real implementation block.");
            Console.WriteLine();

            // Check if credentials.json is already present.
            if (!File.Exists(GoogleCredentialsFile))
            {
                Console.ForegroundColor = ConsoleColor.DarkYellow;
                Console.WriteLine("  ⚠  credentials.json not found yet. Complete Steps 1-3 above first.");
                Console.ResetColor();
            }
            else
            {
                Console.ForegroundColor = ConsoleColor.Green;
                Console.WriteLine("  ✓  credentials.json detected. Steps 1-3 appear complete.");
                Console.ResetColor();
                Console.WriteLine("  > When you have completed Steps 4-5, re-run Siftlog and press 'G'");
                Console.WriteLine("    to launch the browser-based OAuth authorization flow.");
                Console.WriteLine();

                // STUB ACTIVATION POINT:
                // When the NuGet packages are installed and the using statements
                // are uncommented above, replace this block with:
                //
                //   var driveService = await AuthenticateGoogleDriveAsync();
                //   if (driveService != null)
                //   {
                //       GoogleDriveAuthorized = true;
                //       Console.WriteLine("  ✓ Authorization successful! Google Docs will appear in the Cathedral.");
                //   }
                //
                Console.ForegroundColor = ConsoleColor.DarkGray;
                Console.WriteLine("  (OAuth activation stub — uncomment when packages are installed)");
                Console.ResetColor();
            }

            await Task.Delay(100); // Keeps the method genuinely async
            Console.WriteLine("\n  Press any key to return to Dashboard...");
            Console.ReadKey();
        }

        // ====================================================================
        // GOOGLE DRIVE AUTHENTICATION (REAL IMPLEMENTATION — CURRENTLY STUBBED)
        // ====================================================================
        // ACTIVATE THIS METHOD: When Google.Apis.Drive.v3 and Google.Apis.Auth
        // packages are installed, uncomment the inner block and the using lines.
        //
        // What it does step by step:
        //   1. Reads credentials.json (the client secret from GCP).
        //   2. Calls GoogleWebAuthorizationBroker.AuthorizeAsync(), which:
        //      a. Opens your default browser to the Google sign-in page.
        //      b. You log in and grant read-only Drive access.
        //      c. Google redirects to localhost with an auth code.
        //      d. The broker exchanges the code for an access + refresh token.
        //      e. Tokens are saved to disk at:
        //         %APPDATA%\Siftlog\Google.Apis.Auth.OAuth2.Responses
        //      f. Subsequent runs use the cached token (no browser popup).
        //   3. Returns a DriveService object ready to list/download files.
        // ====================================================================
        private static async Task<object?> AuthenticateGoogleDriveAsync()
        {
            // ── UNCOMMENT THIS BLOCK WHEN PACKAGES ARE INSTALLED ────────────
            /*
            try
            {
                UserCredential credential;
                using (var stream = new FileStream(GoogleCredentialsFile, FileMode.Open, FileAccess.Read))
                {
                    credential = await GoogleWebAuthorizationBroker.AuthorizeAsync(
                        GoogleClientSecrets.FromStream(stream).Secrets,
                        new[] { DriveService.Scope.DriveReadonly },
                        "user",
                        CancellationToken.None,
                        new FileDataStore(
                            Path.Combine(
                                Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                                "Siftlog"),
                            fullPath: true));
                }

                return new DriveService(new BaseClientService.Initializer
                {
                    HttpClientInitializer = credential,
                    ApplicationName = "Siftlog Cathedral"
                });
            }
            catch (Exception ex)
            {
                Console.ForegroundColor = ConsoleColor.DarkRed;
                Console.WriteLine($"  > Google Auth failed: {ex.Message}");
                Console.ResetColor();
                return null;
            }
            */
            // ── END STUB ────────────────────────────────────────────────────

            await Task.Delay(10);
            return null; // Stub return until packages are installed.
        }

        // ====================================================================
        // GOOGLE DRIVE STATUS CHECK
        // Determines if the user has already completed OAuth (token cached on disk).
        // This runs at startup so the dashboard shows the correct status immediately.
        // ====================================================================
        private static void CheckGoogleDriveStatus()
        {
            // The Google.Apis token store saves a file called Google.Apis.Auth.OAuth2.Responses
            // in the ApplicationData folder. If it exists, the user has previously authorized.
            string tokenDir = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                "Siftlog");
            string tokenFile = Path.Combine(tokenDir, "Google.Apis.Auth.OAuth2.Responses");

            GoogleDriveAuthorized = File.Exists(tokenFile) && File.Exists(GoogleCredentialsFile);
        }

        // ====================================================================
        // SSH TUNNEL DAEMON (ENHANCED — Pinggy with localhost.run fallback)
        // ====================================================================
        // HOW SSH REVERSE TUNNELS WORK:
        //   A reverse tunnel connects FROM your machine TO a public relay server.
        //   The relay server then forwards incoming public internet traffic BACK
        //   to your local port (5000). This makes your local web server visible
        //   on the internet without needing to open your router's firewall.
        //
        //   Pinggy: Free tier gives you a random URL (https://XXXX.a.free.pinggy.link)
        //   that changes every session. Their paid tier gives you a fixed domain.
        //   The relay runs at a.pinggy.io on port 443 (HTTPS) — this bypasses
        //   most corporate firewalls that block non-standard SSH port 22.
        //
        //   localhost.run: Another free relay with no account required.
        //   Used as automatic fallback if Pinggy is unavailable.
        //
        // WHY THE PREVIOUS VERSION SOMETIMES MISSED THE URL:
        //   - Pinggy outputs its URL to STDERR (not STDOUT), mixed with ANSI
        //     color escape codes like \x1b[32m that confuse regex matching.
        //   - The URL format changed slightly in newer Pinggy versions.
        //   This version strips ANSI codes before matching and tries multiple
        //   regex patterns to maximize URL capture rate.
        // ====================================================================
        private static void StartSshTunnel()
        {
            try
            {
                // Kill any lingering SSH processes from a previous session.
                // This prevents "port already in use" errors on the Pinggy side.
                foreach (var pr in Process.GetProcessesByName("ssh"))
                {
                    try { pr.Kill(); } catch { /* ignore — process may have already exited */ }
                }

                // Brief pause to let killed processes fully release their resources.
                Thread.Sleep(500);

                Console.ForegroundColor = ConsoleColor.DarkGray;
                Console.WriteLine("\n  [TUNNEL] Establishing Pinggy gateway... (this may take 10-20 seconds)");
                Console.ResetColor();

                // Build the SSH tunnel command for Pinggy.
                // Flags explained:
                //   -p 443          : Connect on HTTPS port (avoids firewall blocks on port 22)
                //   StrictHostKeyChecking=accept-new : Auto-accept the Pinggy host key on first run.
                //                     After first run, it's saved in ~/.ssh/known_hosts.
                //   ServerAliveInterval=30 : Send a keepalive ping every 30 seconds to prevent
                //                     idle disconnection by NAT routers and corporate firewalls.
                //   ServerAliveCountMax=3  : If 3 keepalives go unanswered, declare the tunnel dead.
                //   -R0:localhost:5000     : The reverse tunnel magic. -R = reverse, 0 = let the
                //                     server pick a random port, localhost:5000 = our target.
                var sshArgs = "-p 443 " +
                    "-o StrictHostKeyChecking=accept-new " +
                    "-o ServerAliveInterval=30 " +
                    "-o ServerAliveCountMax=3 " +
                    "-R0:localhost:5000 a.pinggy.io";

                var psi = new ProcessStartInfo("ssh", sshArgs)
                {
                    RedirectStandardOutput = true,
                    RedirectStandardError = true,
                    UseShellExecute = false,
                    CreateNoWindow = true
                };

                var sshProcess = Process.Start(psi);
                if (sshProcess == null)
                {
                    TunnelUrl = "Gateway Offline — SSH process failed to start.";
                    return;
                }

                // Handler for both stdout and stderr from the SSH process.
                // ANSI stripping + multiple URL patterns = robust URL capture.
                void DataHandler(string? raw)
                {
                    if (string.IsNullOrWhiteSpace(raw)) return;

                    // Strip ANSI terminal escape codes (e.g., \x1b[32m for green text).
                    // Pinggy uses these for its colored output, which breaks regex matching.
                    string clean = Regex.Replace(raw, @"\x1b\[[0-9;]*[mGKH]", "").Trim();

                    // Try multiple URL patterns from most to least specific.
                    // Pinggy has changed its URL format across versions, so we cast a wide net.
                    string[] urlPatterns = {
                        @"https?://[a-zA-Z0-9\-]+\.a\.free\.pinggy\.link[^\s]*",  // Pinggy free tier (current)
                        @"https?://[a-zA-Z0-9\-]+\.pinggy\.[^\s]+",               // Pinggy other formats
                        @"https?://[a-zA-Z0-9\-]+\.lhr\.life[^\s]*",              // localhost.run format
                        @"https?://[^\s]*pinggy[^\s]*",                            // Generic Pinggy fallback
                        @"https?://[^\s]+"                                         // Any HTTPS URL as last resort
                    };

                    foreach (var pattern in urlPatterns)
                    {
                        var m = Regex.Match(clean, pattern);
                        if (m.Success && m.Value.Length > 10) // Sanity-check length
                        {
                            TunnelUrl = m.Value;
                            Console.ForegroundColor = ConsoleColor.Green;
                            Console.WriteLine($"\n  [GATEWAY LIVE] ✓ {TunnelUrl}");
                            Console.WriteLine("  [GATEWAY TIP] Share this URL — it works anywhere on the internet!");
                            Console.ResetColor();
                            return;
                        }
                    }

                    // If no URL was found, print the raw output for diagnostics.
                    // This helps during troubleshooting — you can see exactly what
                    // Pinggy is saying even if our regex doesn't match it yet.
                    if (clean.Length > 3 && !clean.Contains("Warning"))
                    {
                        Console.ForegroundColor = ConsoleColor.DarkGray;
                        Console.WriteLine($"  [TUNNEL TRACE] {clean}");
                        Console.ResetColor();
                    }
                }

                sshProcess.OutputDataReceived += (s, e) => DataHandler(e.Data);
                sshProcess.ErrorDataReceived += (s, e) => DataHandler(e.Data);
                sshProcess.BeginOutputReadLine();
                sshProcess.BeginErrorReadLine();

                // Wait up to 30 seconds to see if Pinggy gives us a URL.
                // If not, try localhost.run as a fallback.
                int waitCount = 0;
                while (TunnelUrl == "Awaiting Ignition..." && waitCount < 60)
                {
                    Thread.Sleep(500);
                    waitCount++;
                }

                // Fallback: try localhost.run if Pinggy didn't produce a URL in time.
                if (TunnelUrl == "Awaiting Ignition...")
                {
                    Console.ForegroundColor = ConsoleColor.Yellow;
                    Console.WriteLine("  [TUNNEL] Pinggy URL not detected within 30s. Trying localhost.run fallback...");
                    Console.ResetColor();

                    // Kill Pinggy and try localhost.run.
                    try { sshProcess.Kill(); } catch { }
                    StartLocalhostRunTunnel();
                }
            }
            catch (Exception ex)
            {
                TunnelUrl = "Gateway Offline — SSH initialization failed.";
                Console.ForegroundColor = ConsoleColor.DarkRed;
                Console.WriteLine($"  [TUNNEL ERROR] {ex.Message}");
                Console.ResetColor();
            }
        }

        // ====================================================================
        // FALLBACK TUNNEL: localhost.run
        // localhost.run is a free, no-account-required SSH tunnel relay.
        // It uses the exact same SSH reverse tunnel mechanism as Pinggy.
        // URL format example: https://abcd1234.lhr.life
        // ====================================================================
        private static void StartLocalhostRunTunnel()
        {
            try
            {
                var psi = new ProcessStartInfo("ssh",
                    "-o StrictHostKeyChecking=accept-new " +
                    "-o ServerAliveInterval=30 " +
                    "-R 80:localhost:5000 nokey@localhost.run")
                {
                    RedirectStandardOutput = true,
                    RedirectStandardError = true,
                    UseShellExecute = false,
                    CreateNoWindow = true
                };

                var p = Process.Start(psi);
                if (p == null) return;

                void Handler(string? d)
                {
                    if (string.IsNullOrWhiteSpace(d)) return;
                    string clean = Regex.Replace(d, @"\x1b\[[0-9;]*[mGKH]", "").Trim();
                    var m = Regex.Match(clean, @"https?://[a-zA-Z0-9\-]+\.lhr\.life[^\s]*");
                    if (m.Success)
                    {
                        TunnelUrl = m.Value;
                        Console.ForegroundColor = ConsoleColor.Green;
                        Console.WriteLine($"\n  [GATEWAY LIVE — localhost.run] ✓ {TunnelUrl}");
                        Console.ResetColor();
                    }
                }

                p.OutputDataReceived += (s, e) => Handler(e.Data);
                p.ErrorDataReceived += (s, e) => Handler(e.Data);
                p.BeginOutputReadLine();
                p.BeginErrorReadLine();
            }
            catch (Exception ex)
            {
                TunnelUrl = "All Gateways Offline.";
                Console.WriteLine($"  [FALLBACK TUNNEL ERROR] {ex.Message}");
            }
        }

        // ====================================================================
        // TUNNEL HANDSHAKE SETUP (SSH Key Generation)
        // ====================================================================
        // WHY WE NEED SSH KEYS:
        //   Pinggy and most SSH relays require key-based authentication rather
        //   than password authentication (for security). This method generates
        //   an Ed25519 keypair (~modern, compact, fast~) in your ~/.ssh/ folder
        //   if one doesn't already exist.
        //
        //   Generated files:
        //     ~/.ssh/id_ed25519      — private key (never share this)
        //     ~/.ssh/id_ed25519.pub  — public key (shared with servers automatically)
        //
        //   Ed25519 is preferred over RSA because:
        //   - Faster to generate and use
        //   - Smaller key size (256-bit vs 4096-bit RSA for equivalent security)
        //   - Supported by all modern SSH servers including Pinggy
        // ====================================================================
        private static void CheckTunnelStatus()
        {
            string sshDir = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), ".ssh");
            string keyPath = Path.Combine(sshDir, "id_ed25519");
            TunnelHandshakeComplete = File.Exists(keyPath);
        }

        private static void SetupTunnelHandshake()
        {
            Console.Clear();
            Console.ForegroundColor = ConsoleColor.Magenta;
            Console.WriteLine("\n  [ SIFTLOG SECURITY HANDSHAKE — SSH KEY GENERATION ]");
            Console.ResetColor();
            Console.WriteLine("  Generating cryptographic identity for the Pinggy Gateway...\n");

            string sshDir = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), ".ssh");
            string keyPath = Path.Combine(sshDir, "id_ed25519");

            // Create the .ssh directory if it doesn't exist yet.
            // This happens on fresh Windows installs that haven't used SSH before.
            if (!Directory.Exists(sshDir))
            {
                Directory.CreateDirectory(sshDir);
                Console.WriteLine($"  > Created directory: {sshDir}");
            }

            if (!File.Exists(keyPath))
            {
                try
                {
                    // Run ssh-keygen to generate the Ed25519 key pair.
                    // -t ed25519 : key type
                    // -N ""      : empty passphrase (so the tunnel runs without user input)
                    // -f path    : output file location
                    var psi = new ProcessStartInfo("ssh-keygen",
                        $"-t ed25519 -N \"\" -f \"{keyPath}\"")
                    {
                        UseShellExecute = false,
                        CreateNoWindow = true,
                        RedirectStandardOutput = true,
                        RedirectStandardError = true
                    };
                    var proc = Process.Start(psi);
                    proc?.WaitForExit();

                    if (proc?.ExitCode == 0)
                    {
                        Console.ForegroundColor = ConsoleColor.Green;
                        Console.WriteLine("  > SSH Ed25519 keypair generated successfully.");
                        Console.ResetColor();
                        Console.WriteLine($"  > Private key: {keyPath}");
                        Console.WriteLine($"  > Public key:  {keyPath}.pub");
                    }
                    else
                    {
                        Console.ForegroundColor = ConsoleColor.DarkRed;
                        Console.WriteLine("  > ssh-keygen exited with an error. Is OpenSSH installed?");
                        Console.WriteLine("  > Windows 10/11 includes OpenSSH by default.");
                        Console.WriteLine("  > Check: Settings → Optional Features → OpenSSH Client.");
                        Console.ResetColor();
                        Console.WriteLine("\n  Press any key to return...");
                        Console.ReadKey();
                        return;
                    }
                }
                catch (Exception ex)
                {
                    Console.ForegroundColor = ConsoleColor.DarkRed;
                    Console.WriteLine($"  > Key generation failed: {ex.Message}");
                    Console.ResetColor();
                    Console.WriteLine("\n  Press any key to return...");
                    Console.ReadKey();
                    return;
                }
            }
            else
            {
                Console.ForegroundColor = ConsoleColor.Yellow;
                Console.WriteLine("  > SSH keypair already exists. Skipping generation.");
                Console.WriteLine($"  > Found at: {keyPath}");
                Console.ResetColor();
            }

            Console.WriteLine("\n  > Handshake complete. The tunnel will connect on next Ignition.");
            TunnelHandshakeComplete = true;

            Console.WriteLine("\n  Press any key to return to Dashboard...");
            Console.ReadKey();
        }

        // ====================================================================
        // FRONT-END: CONSOLE DASHBOARD
        // ====================================================================
        private static void PrintDashboard()
        {
            Console.Clear();
            Console.ForegroundColor = ConsoleColor.Cyan;
            Console.WriteLine(@"
   ███████╗██╗███████╗████████╗██╗      ██████╗  ██████╗ 
   ██╔════╝██║██╔════╝╚══██╔══╝██║     ██╔═══██╗██╔════╝ 
   ███████╗██║█████╗     ██║   ██║     ██║   ██║██║  ███╗
   ╚════██║██║██╔══╝     ██║   ██║     ██║   ██║██║   ██║
   ███████║██║██║        ██║   ███████╗╚██████╔╝╚██████╔╝
   ╚══════╝╚═╝╚═╝        ╚═╝   ╚══════╝ ╚═════╝  ╚═════╝ ");
            Console.ForegroundColor = ConsoleColor.White;
            Console.WriteLine("  SIFTLOG CATHEDRAL: Pulling text out of the mud since 2026");
            Console.WriteLine("  Team: Paul Gydos (paul@gydos.org), Gemini, and Claude");
            Console.WriteLine("  ─────────────────────────────────────────────────────────────");
            Console.WriteLine("  Aggregate text documents (.txt, .vim, .md, .rtf, .pdf, .doc, ");
            Console.WriteLine("  .docx,and Google Docs) into a readable reverse-chronological ");
            Console.WriteLine("  blog-like stream, and serves it by browser for review on other ");
			Console.WriteLine("  devices. Break out into individual documents via hyperlinks.");
            Console.WriteLine("  ─────────────────────────────────────────────────────────────");

            Console.ResetColor();
        }

        // ====================================================================
        // FRONT-END: HTML CATHEDRAL (MAIN BLOG FEED)
        // ====================================================================
        // GenerateCathedralUI is the main rendering engine. It:
        //   1. Enumerates all files in all source directories with supported extensions.
        //   2. De-duplicates the file list (prevent double entries if folders overlap).
        //   3. Sorts files by LastWriteTime (reverse chronological = newest first).
        //   4. Generates an HTML "card" for each file with:
        //      - Clickable title (links to /view?path=...)
        //      - File type badge + directory badge
        //      - A preview of the content (first 2500 chars, truncated with gradient fade)
        //      - An EXPAND button that reveals the full content inline
        //   5. Wraps all cards in the nav/network panel + sediment sources list.
        // ====================================================================
        private static string GenerateCathedralUI(List<string> dirs)
        {
            var files = new List<string>();

            // All the document formats the Cathedral can render.
            // Add new extensions here and add a parser branch in ExtractContent().
            string[] exts = { ".txt", ".md", ".doc", ".docx", ".pdf", ".rtf", ".vim", ".log" };

            // IgnoreInaccessible = true is CRITICAL when scanning folders like
            // C:\Users\...\Documents — Windows has many protected sub-directories
            // (AppData, system files) that will throw UnauthorizedAccessException
            // if enumerated normally. This flag silently skips inaccessible paths.
            var options = new EnumerationOptions
            {
                IgnoreInaccessible = true,
                RecurseSubdirectories = true
            };

            foreach (var dir in dirs.Where(Directory.Exists))
            {
                var found = Directory.EnumerateFiles(dir, "*.*", options)
                    .Where(f => exts.Contains(Path.GetExtension(f).ToLower()));
                files.AddRange(found);
            }

            // Remove duplicates — this can happen if two source directories overlap
            // (e.g., user adds both C:\Docs and C:\Docs\Subfolder).
            files = files.Distinct(StringComparer.OrdinalIgnoreCase).ToList();

            // Build an HTML card for each file, sorted newest-first.
            var cards = files
                .OrderByDescending(f =>
                {
                    try { return new FileInfo(f).LastWriteTime; }
                    catch { return DateTime.MinValue; }
                })
                .Select(f =>
                {
                    string ext = Path.GetExtension(f).ToUpper();
                    if (string.IsNullOrEmpty(ext)) ext = "FILE";

                    // Each card gets a unique ID based on the file path hash.
                    // This is how the JS toggle knows which div to expand/collapse.
                    string cardId = Math.Abs(f.GetHashCode()).ToString();

                    string preview = ExtractContent(f, isPreview: true);
                    string lastMod = "";
                    try { lastMod = new FileInfo(f).LastWriteTime.ToString("MMM dd yyyy"); }
                    catch { }

                    return $@"
                    <div class='card'>
                        <a class='title' href='/view?path={HttpUtility.UrlEncode(f)}' target='_blank'>{HttpUtility.HtmlEncode(Path.GetFileName(f))}</a>
                        <div class='badge-container'>
                            <span class='badge type'>{ext}</span>
                            <span class='badge dir'>📁 {HttpUtility.HtmlEncode(Path.GetDirectoryName(f) ?? "")}</span>
                            {(lastMod != "" ? $"<span class='badge date'>📅 {lastMod}</span>" : "")}
                        </div>
                        <div class='preview' id='prev-{cardId}'>{preview}</div>
                        <div class='expand-btn' onclick=""toggleDoc('prev-{cardId}', this)"">EXPAND DOCUMENT ↓</div>
                    </div>";
                })
                .ToList();

            string localIp = GetLocalIPAddress();

            // Build the folder source badges for the header panel.
            string folderBadges = string.Join("",
                dirs.Select(d => $"<span class='folder-badge'>📁 {HttpUtility.HtmlEncode(d)}</span>"));

            return $@"<!DOCTYPE html>
<html lang='en'>
<head>
    <meta charset='UTF-8'>
    <meta name='viewport' content='width=device-width, initial-scale=1.0'>
    <title>Siftlog Cathedral</title>
    <style>{GetCSS()}</style>
    <script>
        // Toggle a card between preview (collapsed) and full (expanded) mode.
        function toggleDoc(id, btn) {{
            let el = document.getElementById(id);
            el.classList.toggle('open');
            btn.innerText = el.classList.contains('open') ? 'COLLAPSE ↑' : 'EXPAND DOCUMENT ↓';
        }}
    </script>
</head>
<body>
    <div class='nav'>
        <h1>Siftlog Cathedral</h1>
        <div class='network-panel'>
            <div><b>LOCAL:</b> <a href='http://localhost:5000'>http://localhost:5000</a></div>
            <div><b>NETWORK:</b> <a href='http://{localIp}:5000'>http://{localIp}:5000</a></div>
            <div><b>GATEWAY:</b> <span class='gateway-url'>{(TunnelUrl.StartsWith("http") ? $"<a href='{TunnelUrl}' target='_blank'>{TunnelUrl}</a>" : TunnelUrl)}</span></div>
        </div>
        <div class='status'>LAST SIFTED: {LastSiftedTime} — {cards.Count} DOCUMENTS INDEXED</div>
        <div class='mapped-folders'>
            <strong>Sediment Sources:</strong>
            <div class='folder-list'>{folderBadges}</div>
        </div>
    </div>
    <div class='main'>
        {(cards.Any() ? string.Join("", cards) : "<div class='empty-state'><h2>📭 Cathedral is Empty</h2><p>No supported documents were found in your Sediment Sources. Try adding a folder with text files, markdown, PDFs, or Word documents.</p></div>")}
    </div>
</body>
</html>";
        }

        // ====================================================================
        // FRONT-END: SINGLE DOCUMENT VIEWER
        // ====================================================================
        private static string GenerateViewerUI(string filePath, string body) => $@"<!DOCTYPE html>
<html lang='en'>
<head>
    <meta charset='UTF-8'>
    <meta name='viewport' content='width=device-width, initial-scale=1.0'>
    <title>{HttpUtility.HtmlEncode(Path.GetFileName(filePath))} — Siftlog</title>
    <style>{GetCSS()}</style>
</head>
<body class='viewer'>
    <div class='nav'>
        <a href='/' class='btn'>← BACK TO CATHEDRAL</a>
        <h1>{HttpUtility.HtmlEncode(Path.GetFileName(filePath))}</h1>
        <div class='status'>📁 {HttpUtility.HtmlEncode(Path.GetDirectoryName(filePath) ?? "")}</div>
    </div>
    <div class='main'>
        <div class='card full'>{body}</div>
    </div>
</body>
</html>";

        // ====================================================================
        // STYLESHEET
        // Design philosophy: clean, editorial, monospaced-accented.
        // The color palette uses a crisp white-on-light-slate base with a
        // bold blue accent. Monospace fonts for file paths and code content.
        // The card shadow and border system creates depth without clutter.
        //
        // CSS VARIABLE GUIDE (customize these to retheme the entire Cathedral):
        //   --bg       : page background color
        //   --text     : primary body text color
        //   --accent   : interactive elements (links, buttons, badges)
        //   --card     : card background
        //   --border   : card and panel borders
        //   --tag-bg   : muted badge backgrounds
        //   --tag-text : muted badge text
        // ====================================================================
        private static string GetCSS() => @"
            :root {
                --bg: #f8fafc;
                --text: #0f172a;
                --accent: #2563eb;
                --accent-hover: #1d4ed8;
                --card: #ffffff;
                --border: #e2e8f0;
                --tag-bg: #f1f5f9;
                --tag-text: #475569;
                --success: #16a34a;
            }

            *, *::before, *::after { box-sizing: border-box; }

            body {
                background: var(--bg);
                color: var(--text);
                font-family: 'Segoe UI', 'Helvetica Neue', system-ui, sans-serif;
                margin: 0;
                line-height: 1.65;
                font-size: 16px;
            }

            /* Navigation / Header */
            .nav {
                background: #fff;
                padding: 28px 10%;
                border-bottom: 4px solid var(--accent);
                box-shadow: 0 4px 20px rgba(0,0,0,0.06);
            }

            .nav h1 {
                margin: 0 0 14px 0;
                font-size: 34px;
                font-weight: 900;
                letter-spacing: -1.5px;
                color: var(--text);
            }

            /* Network Status Panel */
            .network-panel {
                display: flex;
                flex-wrap: wrap;
                gap: 20px;
                font-family: 'Consolas', 'Courier New', monospace;
                font-size: 13px;
                color: #334155;
                background: var(--tag-bg);
                padding: 12px 16px;
                border-radius: 8px;
                border: 1px solid var(--border);
                margin-bottom: 12px;
            }

            .network-panel a { color: var(--accent); text-decoration: none; }
            .network-panel a:hover { text-decoration: underline; }
            .gateway-url { color: var(--accent); font-weight: bold; }
            .gateway-url a { color: var(--success); }

            /* Status Line */
            .status {
                font-size: 11px;
                font-weight: 800;
                color: #64748b;
                text-transform: uppercase;
                letter-spacing: 0.5px;
                margin-bottom: 14px;
            }

            /* Sediment Sources / Folder List */
            .mapped-folders { font-size: 13px; color: #475569; border-top: 1px dashed var(--border); padding-top: 12px; }
            .mapped-folders strong { color: var(--text); display: block; margin-bottom: 8px; }
            .folder-list { display: flex; flex-wrap: wrap; gap: 8px; }
            .folder-badge {
                background: #e2e8f0;
                padding: 4px 12px;
                border-radius: 20px;
                font-family: 'Consolas', monospace;
                font-size: 12px;
                color: var(--tag-text);
                white-space: nowrap;
                overflow: hidden;
                text-overflow: ellipsis;
                max-width: 320px;
            }

            /* Main Content Area */
            .main { max-width: 960px; margin: 45px auto; padding: 0 24px; }

            /* Document Cards */
            .card {
                background: var(--card);
                border: 1px solid var(--border);
                border-radius: 16px;
                padding: 40px 48px;
                margin-bottom: 32px;
                box-shadow: 0 2px 12px rgba(0,0,0,0.04), 0 0 0 1px rgba(0,0,0,0.02);
                transition: box-shadow 0.2s ease;
            }
            .card:hover { box-shadow: 0 6px 24px rgba(0,0,0,0.08); }

            /* Document Title (clickable link) */
            .title {
                font-size: 26px;
                color: var(--accent);
                text-decoration: none;
                font-weight: 800;
                display: block;
                line-height: 1.25;
                margin-bottom: 4px;
            }
            .title:hover { color: var(--accent-hover); text-decoration: underline; }

            /* Badge Row */
            .badge-container { display: flex; flex-wrap: wrap; gap: 8px; margin: 14px 0 24px 0; align-items: center; }
            .badge {
                font-family: 'Consolas', monospace;
                font-size: 12px;
                padding: 5px 10px;
                border-radius: 6px;
                font-weight: 700;
            }
            .badge.type { background: var(--accent); color: white; }
            .badge.dir { background: var(--tag-bg); color: var(--tag-text); border: 1px solid var(--border); }
            .badge.date { background: #ecfdf5; color: var(--success); border: 1px solid #bbf7d0; }

            /* Document Preview / Content Area */
            .preview, .full {
                white-space: pre-wrap;
                word-wrap: break-word;
                font-family: 'Consolas', 'Courier New', monospace;
                font-size: 14px;
                color: #334155;
                line-height: 1.7;
            }

            /* Collapsed preview with bottom gradient fade */
            .preview {
                max-height: 380px;
                overflow: hidden;
                position: relative;
                -webkit-mask-image: linear-gradient(to bottom, black 60%, transparent 100%);
                mask-image: linear-gradient(to bottom, black 60%, transparent 100%);
            }

            /* Expanded state — remove the height cap and gradient */
            .preview.open {
                max-height: none;
                -webkit-mask-image: none;
                mask-image: none;
            }

            /* Expand / Collapse Button */
            .expand-btn {
                margin-top: 20px;
                color: var(--accent);
                font-weight: 800;
                cursor: pointer;
                font-size: 13px;
                text-transform: uppercase;
                letter-spacing: 0.5px;
                border-top: 1px dashed var(--border);
                padding-top: 14px;
                user-select: none;
            }
            .expand-btn:hover { color: var(--accent-hover); }

            /* Back button in viewer mode */
            .btn {
                text-decoration: none;
                color: var(--accent);
                border: 2px solid var(--accent);
                padding: 8px 18px;
                border-radius: 8px;
                float: right;
                font-weight: 800;
                font-size: 13px;
                transition: all 0.2s;
            }
            .btn:hover { background: var(--accent); color: white; }

            /* Full document view (Reading Room) */
            .card.full { max-width: 100%; }

            /* Empty state when no files are found */
            .empty-state {
                text-align: center;
                padding: 80px 40px;
                color: var(--tag-text);
            }
            .empty-state h2 { font-size: 28px; margin-bottom: 16px; }

            /* Rendered Markdown styling (when .md files are converted to HTML) */
            .preview h1, .preview h2, .preview h3,
            .full h1, .full h2, .full h3 { font-family: 'Segoe UI', system-ui, sans-serif; }
            .preview a, .full a { color: var(--accent); }
            .preview code, .full code {
                background: var(--tag-bg);
                padding: 2px 6px;
                border-radius: 4px;
                font-family: 'Consolas', monospace;
                font-size: 0.9em;
            }
            .preview blockquote, .full blockquote {
                border-left: 4px solid var(--accent);
                margin: 0;
                padding-left: 16px;
                color: var(--tag-text);
            }

            /* Responsive narrowing on small screens */
            @media (max-width: 768px) {
                .nav { padding: 20px 5%; }
                .main { padding: 0 16px; }
                .card { padding: 24px; }
                .network-panel { flex-direction: column; gap: 8px; }
            }
        ";

        // ====================================================================
        // UTILITY: LOCAL IP ADDRESS
        // Finds the machine's local network IP (e.g., 192.168.1.x or 10.x.x.x)
        // for display in the network panel. Falls back to a message if none is found.
        // ====================================================================
        private static string GetLocalIPAddress()
        {
            try
            {
                var host = Dns.GetHostEntry(Dns.GetHostName());
                foreach (var ip in host.AddressList)
                {
                    // AddressFamily.InterNetwork = IPv4
                    // We skip IPv6 (InterNetworkV6) as it's less human-readable
                    if (ip.AddressFamily == AddressFamily.InterNetwork)
                        return ip.ToString();
                }
            }
            catch { /* If DNS resolution fails, return the fallback string below */ }
            return "Local IP Not Found";
        }

        // ====================================================================
        // UTILITY: FOLDER PICKER (Windows Forms Native Dialog)
        // ====================================================================
        // Uses the Windows native FolderBrowserDialog which requires:
        //   1. [STAThread] on Main (done above)
        //   2. <UseWindowsForms>true</UseWindowsForms> in .csproj (done)
        //   3. net10.0-windows target framework (done)
        //
        // The dialog must run on an STA thread (Single-Threaded Apartment).
        // Because Main() is already [STAThread], we can call this directly.
        // However, if called from an async context, we need to marshal it back
        // to an STA thread explicitly — hence the Thread + ApartmentState dance.
        // ====================================================================
        private static string? GetFolderViaPicker()
        {
            string? path = null;
            var thread = new Thread(() =>
            {
                using var dialog = new FolderBrowserDialog
                {
                    Description = "Select a Sediment Source for the Cathedral.",
                    ShowNewFolderButton = false,
                    // UseDescriptionForTitle makes the description appear as the dialog title bar text
                    // on Windows Vista+, which looks cleaner.
                    UseDescriptionForTitle = true
                };

                if (dialog.ShowDialog() == DialogResult.OK)
                    path = dialog.SelectedPath;
            });

            thread.SetApartmentState(ApartmentState.STA); // ESSENTIAL — without this, COM throws
            thread.Start();
            thread.Join(); // Wait for the dialog to close before returning
            return path;
        }

        // ====================================================================
        // UTILITY: SAVE SETTINGS
        // ====================================================================
        private static void SaveSettings()
        {
            try
            {
                File.WriteAllText(SettingsFile,
                    JsonSerializer.Serialize(TargetDirectories,
                        new JsonSerializerOptions { WriteIndented = true }));
            }
            catch (Exception ex)
            {
                Console.ForegroundColor = ConsoleColor.DarkRed;
                Console.WriteLine($"  > Warning: Could not save settings: {ex.Message}");
                Console.ResetColor();
            }
        }

        // ====================================================================
        // UTILITY: CONSOLE SPINNER
        // ====================================================================
        // Provides visual feedback in the console while the web server is
        // scanning directories and extracting document content (which can take
        // a few seconds with large folders or many PDFs).
        // The spinner runs in a background thread and stops when IsProcessing = false.
        // ====================================================================
        private static void RunVisualSpinner()
        {
            string[] frames = { "⠋", "⠙", "⠹", "⠸", "⠼", "⠴", "⠦", "⠧", "⠇", "⠏" };
            int i = 0;
            Console.CursorVisible = false;
            while (IsProcessing)
            {
                Console.Write($"\r  {frames[i++ % frames.Length]} SIFTING SEDIMENT...");
                Thread.Sleep(80);
            }
            Console.Write("\r" + new string(' ', 30) + "\r"); // Clear the spinner line
            Console.CursorVisible = true;
        }

        // ====================================================================
        // CONTENT EXTRACTION ENGINE
        // ====================================================================
        // This is the core of Siftlog Cathedral — the universal document reader.
        // Each file type requires a different extraction strategy:
        //
        //   .md          → Markdig converts Markdown syntax to HTML directly.
        //                  Result is HTML, so it renders formatted in the browser.
        //   .docx        → DocumentFormat.OpenXml (official MS SDK) opens the
        //                  ZIP-based .docx format and reads body text.
        //   .doc         → OpenMcdf reads the legacy binary Compound File format.
        //                  We extract the WordDocument stream and filter ASCII
        //                  printable characters (32-126 + newlines) to get plain text.
        //                  This is not perfect — some binary artifacts may remain.
        //   .pdf         → PdfPig extracts text from each page in document order.
        //   .rtf         → RtfPipe converts RTF markup to HTML.
        //   Everything else → Read as plain text with UTF-8 encoding.
        //
        //   isPreview = true  → Truncate to 2500 characters for the card feed view.
        //   isPreview = false → Return full content for the single-document viewer.
        //
        // FUTURE: Add Google Docs extraction here. When a file path starts with
        //         "gdrive://" (a synthetic scheme we define), call the Drive API
        //         to export the document as plain text and return that.
        // ====================================================================
        private static string ExtractContent(string path, bool isPreview)
        {
            if (!File.Exists(path))
                return "<em style='color:#999'>File moved, deleted, or inaccessible.</em>";

            string ext = Path.GetExtension(path).ToLower();

            try
            {
                string content;

                switch (ext)
                {
                    case ".md":
                        // Markdig produces HTML — no HtmlEncode needed here since
                        // it's already safe HTML. The pipeline configures common extensions.
                        var pipeline = new MarkdownPipelineBuilder()
                            .UseAdvancedExtensions()
                            .Build();
                        content = Markdown.ToHtml(File.ReadAllText(path), pipeline);
                        break;

                    case ".docx":
                        using (var doc = WordprocessingDocument.Open(path, isEditable: false))
                        {
                            // InnerText concatenates all text runs from the document body.
                            // This strips formatting but is reliable across all .docx versions.
                            string raw = doc.MainDocumentPart?.Document?.Body?.InnerText ?? "";
                            content = HttpUtility.HtmlEncode(raw);
                        }
                        break;

                    case ".doc":
                        // .doc is a binary format (OLE Compound Document).
                        // We extract the WordDocument stream and filter to printable ASCII.
                        // This is a "best effort" extraction — not as clean as .docx.
                        using (var cf = new CompoundFile(path))
                        {
                            var stream = cf.RootStorage.GetStream("WordDocument");
                            byte[] data = stream.GetData();
                            // Keep only printable ASCII characters and newlines
                            string raw = Encoding.ASCII.GetString(
                                data.Where(b => (b >= 32 && b <= 126) || b == 10 || b == 13).ToArray());
                            content = HttpUtility.HtmlEncode(raw);
                        }
                        break;

                    case ".pdf":
                        using (var pdf = PdfDocument.Open(path))
                        {
                            // GetPages() returns pages in document order.
                            // We join page texts with double newlines for readability.
                            content = HttpUtility.HtmlEncode(
                                string.Join("\n\n— Page Break —\n\n",
                                    pdf.GetPages().Select(p => p.Text)));
                        }
                        break;

                    case ".rtf":
                        // RtfPipe converts the RTF markup to clean HTML.
                        // The output is already HTML-safe.
                        content = RtfPipe.Rtf.ToHtml(File.ReadAllText(path));
                        break;

                    default:
                        // Fallback: treat as plain text (.txt, .vim, .log, etc.)
                        // Read with UTF-8 — fall back to Latin-1 if that fails.
                        string rawText;
                        try { rawText = File.ReadAllText(path, Encoding.UTF8); }
                        catch { rawText = File.ReadAllText(path, Encoding.Latin1); }
                        content = HttpUtility.HtmlEncode(rawText);
                        break;
                }

                // If in preview mode, truncate and add an ellipsis.
                // 2500 characters is roughly 400-500 words — enough to give context
                // without making the main feed feel overwhelming.
                if (isPreview && content.Length > 2500)
                    return content.Substring(0, 2500) + "\n\n<em>... [truncated — click title or EXPAND to read more]</em>";

                return content;
            }
            catch (Exception ex)
            {
                // Catch-all for locked files, encrypted docs, corrupt archives, etc.
                return $"<em style='color:#f87171'>[Could not read document: {HttpUtility.HtmlEncode(ex.Message)}]</em>";
            }
        }
    }
}

/* ============================================================================
 * AGENTIC BUILD LOOP — STRATEGY NOTES
 * ============================================================================
 * You asked about automating the "paste → build → test → iterate" cycle.
 * Here are the approaches in order of complexity:
 *
 * OPTION A: PowerShell File Watcher (zero install, see Watch.ps1)
 *   A companion script (Watch.ps1) watches Program.cs for changes.
 *   When you save the file, it automatically runs `dotnet build` and prints
 *   any errors to the console. If the build passes, it runs `dotnet run`.
 *   This eliminates the manual "copy → paste → Alt-Tab → run" loop.
 *   Delivered alongside this Program.cs.
 *
 * OPTION B: Claude Code (Anthropic's CLI agent)
 *   Claude Code is a terminal agent that can read your code, run build
 *   commands, see the errors, fix the code, and repeat until it compiles.
 *   Install: npm install -g @anthropic-ai/claude-code
 *   Usage: `claude` in your project directory.
 *   This is the recommended escalation from Option A.
 *
 * OPTION C: Ralph / Aider (third-party agentic coding tools)
 *   aider (https://aider.chat) can be run in your project directory and
 *   given instructions like "fix all compilation errors" and it will iterate.
 *   Aider works well with Claude 3.5 Sonnet as its backend model.
 *
 * VERSIONING WORKFLOW RECOMMENDATION:
 *   1. Press 'V' in the console to snapshot before each major change.
 *   2. Use `git log --oneline` to see your snapshot history.
 *   3. Use `git checkout <hash> -- Program.cs` to restore a specific version.
 *   4. Set up a GitHub repo for remote backup:
 *      git remote add origin https://github.com/yourusername/siftlog-cathedral.git
 *      git push -u origin main
 * ============================================================================
 */