/* ============================================================================
 *  ███████╗██╗███████╗████████╗██╗      ██████╗  ██████╗ 
 *  ██╔════╝██║██╔════╝╚══██╔══╝██║     ██╔═══██╗██╔════╝ 
 *  ███████╗██║█████╗     ██║   ██║     ██║   ██║██║  ███╗
 *  ╚════██║██║██╔══╝     ██║   ██║     ██║   ██║██║   ██║
 *  ███████║██║██║        ██║   ███████╗╚██████╔╝╚██████╔╝
 *  ╚══════╝╚═╝╚═╝        ╚═╝   ╚══════╝ ╚═════╝  ╚═════╝ 
 * ============================================================================
 *  SIFTLOG CATHEDRAL  —  Pulling text out of the mud since 2026
 * ============================================================================
 *  LEAD ARCHITECT   : Paul Gydos  (paul@gydos.org)
 *  SILICON PEER     : Gemini  (Google DeepMind) — Original co-architect
 *  SILICON PEER     : Claude  (Anthropic)        — Revision architect
 *  LICENSE          : MIT — https://opensource.org/licenses/MIT
 *  REPO             : https://github.com/gydos-dot-org/siftlog_cathedral
 * ----------------------------------------------------------------------------
 *  REVISION HISTORY (add a line each time you save a new version)
 *  v0.1 – Gemini baseline. Core parsing, console UI, Pinggy stub. (y2026m03d22)
 *  v0.2 – Claude: Tunnel fix, folder preview, Google OAuth scaffold,
 *          versioning hook, extended comments, build discipline guide. (y2026m03d23)
 *  v0.3 – Claude: File-visible folder picker (OpenFileDialog workaround),
 *          clean Ctrl+C shutdown (SSH process killed on exit), full environment
 *          build sequence documented in Build Audit, header updated. (y2026m03d23)
 * ============================================================================
 *  [ MISSION STATEMENT & UTILITY ]
 *  Siftlog Cathedral aggregates text documents (.txt, .vim, .md, .rtf, .pdf,
 *  .doc, .docx, and Google Docs) into a readable reverse-chronological
 *  blog-like stream, and serves it by browser for review on other devices.
 *  Break out into individual documents via hyperlinks. 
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
 *  - Git            : Snapshot versioning via console 'V' command
 * ============================================================================
 *  [ BUILD AUDIT — THE EXACT ENVIRONMENT SETUP SEQUENCE FROM SCRATCH ]
 *  Follow these steps in order on a fresh Windows 11 machine.
 *  This documents every tool installed during the v0.1–v0.3 development cycle
 *  so the environment is fully reproducible by any team member.
 *
 *  ── STEP 1: INSTALL GIT ─────────────────────────────────────────────────
 *  Git does NOT ship with Windows by default despite Microsoft owning GitHub.
 *  Install it via winget (built into Windows 11):
 *  > winget install --id Git.Git -e --source winget
 *  After install, CLOSE and REOPEN PowerShell so the PATH refreshes.
 *  Verify: > git --version   (should show git version 2.x.x.windows.x)
 *
 *  ── STEP 2: CONFIGURE GIT IDENTITY ──────────────────────────────────────
 *  Git requires your name and email before it will make any commits.
 *  Run once — stored globally in C:\Users\<you>\.gitconfig:
 *  > git config --global user.email "you@example.com"
 *  > git config --global user.name "Your Name"
 *
 *  ── STEP 3: CREATE THE .NET PROJECT ─────────────────────────────────────
 *  > dotnet new web                            ← creates the scaffold
 *  > dotnet add package DocumentFormat.OpenXml ← .docx support
 *  > dotnet add package Markdig               ← .md support
 *  > dotnet add package OpenMcdf              ← .doc support
 *  > dotnet add package PdfPig               ← .pdf support
 *  > dotnet add package RtfPipe              ← .rtf support
 *  (Google Docs packages — add when OAuth section is activated):
 *  > dotnet add package Google.Apis.Drive.v3
 *  > dotnet add package Google.Apis.Auth
 *
 *  ── STEP 4: INITIALISE GIT REPO ─────────────────────────────────────────
 *  IMPORTANT: Move any backup .cs files OUTSIDE the project folder first.
 *  The C# compiler scans ALL .cs files recursively — a backup Program.cs
 *  inside the project tree will cause "duplicate class" build errors.
 *  Correct structure: C:\siftlog_g\backup\   (outside project root)
 *  Project root:      C:\siftlog_g\siftlog_g\
 *
 *  > cd C:\siftlog_g\siftlog_g
 *  > dotnet new gitignore       ← generates .gitignore excluding bin/ obj/
 *  > git init
 *  > git add .
 *  > git commit -m "Siftlog Cathedral v0.1 — Gemini baseline build"
 *
 *  ── STEP 5: PUSH TO GITHUB ──────────────────────────────────────────────
 *  Create the repo at https://github.com/new first (MIT license, no README).
 *  GitHub will pre-populate a README/LICENSE commit. This causes a conflict.
 *  Solution: use --force on the first push to make your local copy win.
 *  > git remote add origin https://github.com/gydos-dot-org/siftlog_cathedral.git
 *  > git branch -M main
 *  > git push -u origin main --force    ← --force needed only this first time
 *
 *  ── STEP 6: VERSIONING RITUAL (repeat each confirmed working version) ────
 *  > git add .
 *  > git commit -m "Siftlog Cathedral vX.X — description"
 *  > git tag vX.X
 *  > git push
 *  > git push origin vX.X               ← tags must be pushed separately
 *  Tags are visible at: https://github.com/gydos-dot-org/siftlog_cathedral/tags
 * ============================================================================
 *  [ BUILD DISCIPLINE GUIDE — WHEN TO RUN WHAT ]
 *  `dotnet run`     → Daily driver. Incremental build + starts server. Use 95% of the time.
 *  `dotnet build`   → Compile-check without running. Use after large pastes.
 *  `dotnet restore` → Fetch NuGet packages. Only after adding a new <PackageReference>.
 *  `dotnet clean`   → Delete bin/ obj/. Only when getting "file in use" or stale build errors.
 *  Troubleshooting sequence: dotnet clean → dotnet restore → dotnet build → dotnet run
 * ============================================================================
 *  [ PENDING ENHANCEMENTS & ROADMAP ]
 *  - FEATURE: "Search Bar" at the top of the Cathedral to filter by keywords.
 *  - FEATURE: "Metadata Footer" on cards showing File Size (KB) and Word Count.
 *  - FEATURE: "Auto-Launch Gateway" to email the tunnel link on startup.
 *  - FEATURE: "QR Code Generator" in the console so phones can scan the tunnel URL.
 *  - FEATURE: Google Drive / Google Docs integration via OAuth2.
 *              STATUS: Scaffold and guided setup added in v0.2. ✓
 *  - FEATURE: Versioning snapshot via 'V' key in console (Git commit with timestamp).
 *              STATUS: Added in v0.2. ✓
 *  - FEATURE: File-visible folder picker (see files while browsing in GUI dialog).
 *              STATUS: Implemented in v0.3 via OpenFileDialog workaround. ✓
 *  - FEATURE: Clean Ctrl+C shutdown (kill SSH tunnel subprocess on exit).
 *              STATUS: Implemented in v0.3. ✓
 *  - FEATURE: Git/GitHub easy-peasy stubs in [V] section with push guidance.
 *  - FEATURE: Agentic auto-build loop (Claude Code or PowerShell watcher — see Watch.ps1).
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
using System.Windows.Forms;                  // FolderBrowserDialog / OpenFileDialog
using Markdig;                               // Markdown.ToHtml()
using DocumentFormat.OpenXml.Packaging;      // WordprocessingDocument (.docx)
using UglyToad.PdfPig;                       // PdfDocument (.pdf)
using OpenMcdf;                              // CompoundFile (.doc)

// ============================================================================
// NOTE ON GOOGLE DOCS IMPORTS (ACTIVATE WHEN OAUTH IS READY)
// ============================================================================
// Once you run `dotnet add package Google.Apis.Drive.v3` and
// `dotnet add package Google.Apis.Auth`, uncomment these three lines:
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
        // ====================================================================

        private static List<string> TargetDirectories = new();

        private static readonly string SettingsFile =
            Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "siftlog_settings.json");

        private static string TunnelUrl = "Awaiting Ignition...";
        private static string LastSiftedTime = "Pending...";
        private static bool IsProcessing = false;
        private static bool TunnelHandshakeComplete = false;

        private static readonly string GoogleCredentialsFile =
            Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "credentials.json");

        private static bool GoogleDriveAuthorized = false;

        // CHANGE 2 OF 4: Store SSH process reference at class level so the
        // Ctrl+C handler (registered in Main) can kill it cleanly on exit.
        // Previously this was a local variable inside StartSshTunnel() and
        // was unreachable from the shutdown handler — causing the frozen prompt.
        private static Process? SshTunnelProcess = null;

        // ====================================================================
        // ENTRY POINT
        // [STAThread] is REQUIRED for Windows Forms dialogs (OpenFileDialog).
        // ====================================================================
        [STAThread]
        static async Task Main(string[] args)
        {
            Console.OutputEncoding = Encoding.UTF8;
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);

            // CHANGE 3 OF 4: Register Ctrl+C handler BEFORE starting the server.
            // When the user presses Ctrl+C, this kills the SSH tunnel subprocess
            // cleanly before the process exits, which frees the console prompt.
            // Without this, the SSH subprocess keeps a thread alive and the
            // PowerShell prompt appears but accepts no input (frozen cursor).
            Console.CancelKeyPress += (sender, e) =>
            {
                e.Cancel = true; // Prevent immediate hard exit — let us clean up first.
                Console.ForegroundColor = ConsoleColor.Yellow;
                Console.WriteLine("\n\n  [SHUTDOWN] Ctrl+C received. Closing gateway and shutting down...");
                Console.ResetColor();

                // Kill the SSH tunnel subprocess if it's still running.
                if (SshTunnelProcess != null && !SshTunnelProcess.HasExited)
                {
                    try
                    {
                        SshTunnelProcess.Kill();
                        Console.WriteLine("  [SHUTDOWN] Gateway closed.");
                    }
                    catch { /* Process may have already exited — safe to ignore */ }
                }

                // Also kill any other lingering ssh processes from this session.
                foreach (var pr in Process.GetProcessesByName("ssh"))
                {
                    try { pr.Kill(); } catch { }
                }

                Console.WriteLine("  [SHUTDOWN] Cathedral offline. Goodbye.");
                Environment.Exit(0); // Clean exit — returns control to PowerShell.
            };

            CheckTunnelStatus();
            CheckGoogleDriveStatus();

            if (File.Exists(SettingsFile))
            {
                try
                {
                    var json = File.ReadAllText(SettingsFile);
                    var paths = JsonSerializer.Deserialize<List<string>>(json);
                    if (paths != null) TargetDirectories.AddRange(paths.Distinct());
                }
                catch { }
            }

            bool launch = false;
            while (!launch)
            {
                PrintDashboard();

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

                Console.ForegroundColor = ConsoleColor.Blue;
                Console.WriteLine("\n  [ GOOGLE DOCS STATUS ]");
                Console.ResetColor();

                if (GoogleDriveAuthorized)
                {
                    Console.ForegroundColor = ConsoleColor.Green;
                    Console.WriteLine("  > Authorized: Google Docs access is active.");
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
                    Console.WriteLine("  > Not configured. Press 'G' for step-by-step Google Docs setup.");
                    Console.ResetColor();
                }

                Console.WriteLine();
                Console.ForegroundColor = ConsoleColor.White;
                Console.WriteLine("  ─────────────────────────────────────────────────────────");
                Console.WriteLine("  [A] Add Folder    [R] Remove Index    [C] Clear All");
                Console.WriteLine("  [T] Setup Tunnel  [G] Google Docs     [V] Snapshot (Git)");
                Console.WriteLine("  [ENTER] Ignite the Cathedral");
                Console.WriteLine("  ─────────────────────────────────────────────────────────");
                Console.ResetColor();
                Console.Write("\n  Awaiting Command: ");

                var key = Console.ReadKey(true).Key;

                if (key == ConsoleKey.A)
                {
                    string? picked = GetFolderViaPicker();
                    if (!string.IsNullOrEmpty(picked))
                    {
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
                        Thread.Sleep(800);
                    }
                }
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
                else if (key == ConsoleKey.T)
                {
                    SetupTunnelHandshake();
                }
                else if (key == ConsoleKey.G)
                {
                    await RunGoogleDriveSetup();
                }
                else if (key == ConsoleKey.V)
                {
                    TakeVersionSnapshot();
                }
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

            if (TunnelHandshakeComplete)
            {
                _ = Task.Run(() => StartSshTunnel());
            }

            var builder = WebApplication.CreateBuilder(args);
            builder.Logging.SetMinimumLevel(LogLevel.Warning);
            builder.WebHost.UseKestrel(opts => opts.ListenAnyIP(5000));
            var app = builder.Build();

            app.MapGet("/", async (context) =>
            {
                IsProcessing = true;
                LastSiftedTime = DateTime.Now.ToString("dddd, MMM dd yyyy @ HH:mm:ss tt");
                _ = Task.Run(() => RunVisualSpinner());
                try
                {
                    string html = GenerateCathedralUI(TargetDirectories);
                    context.Response.ContentType = "text/html; charset=utf-8";
                    await context.Response.WriteAsync(html);
                }
                catch (Exception ex)
                {
                    await context.Response.WriteAsync(
                        $"<div style='color:red;font-family:monospace;padding:40px;'>" +
                        $"<h2>⚠ Cathedral Engine Error</h2><pre>{ex}</pre></div>");
                }
                finally { IsProcessing = false; }
            });

            app.MapGet("/view", async (context) =>
            {
                string? path = context.Request.Query["path"];
                if (string.IsNullOrEmpty(path))
                {
                    context.Response.StatusCode = 400;
                    await context.Response.WriteAsync("<p>Error: No file path provided.</p>");
                    return;
                }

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

                string body = ExtractContent(path, isPreview: false);
                context.Response.ContentType = "text/html; charset=utf-8";
                await context.Response.WriteAsync(GenerateViewerUI(path, body));
            });

            string localIp = GetLocalIPAddress();
            Console.WriteLine();
            Console.WriteLine("  ═══════════════════════════════════════════════════════════");
            Console.ForegroundColor = ConsoleColor.Green;
            Console.WriteLine($"  [SYSTEM]  : Engine active. Serving from http://localhost:5000");
            Console.WriteLine($"  [NETWORK] : Available on local Wi-Fi at http://{localIp}:5000");
            Console.ResetColor();
            Console.WriteLine("  ═══════════════════════════════════════════════════════════");
            Console.WriteLine("  Press Ctrl+C to shut down the Cathedral cleanly.");
            Console.WriteLine();

            await app.StartAsync();
            Process.Start(new ProcessStartInfo("http://localhost:5000") { UseShellExecute = true });
            await app.WaitForShutdownAsync();
        }

        // ====================================================================
        // FOLDER PREVIEW (console list after picker, before confirm)
        // ====================================================================
        private static void PreviewFolderContents(string folderPath)
        {
            string[] supportedExts = { ".txt", ".md", ".doc", ".docx", ".pdf", ".rtf", ".vim", ".log" };
            try
            {
                var options = new EnumerationOptions { IgnoreInaccessible = true, RecurseSubdirectories = false };
                var files = Directory.EnumerateFiles(folderPath, "*.*", options)
                    .Where(f => supportedExts.Contains(Path.GetExtension(f).ToLower()))
                    .Take(15).ToList();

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
        // ====================================================================
        // FIRST-TIME SETUP (run once in PowerShell — see Build Audit above):
        //   cd C:\siftlog_g\siftlog_g
        //   git init && git add . && git commit -m "Initial commit"
        //
        // GITHUB PUSH (run once to connect to remote):
        //   git remote add origin https://github.com/gydos-dot-org/siftlog_cathedral.git
        //   git branch -M main
        //   git push -u origin main --force   ← --force only needed first time if GitHub
        //                                        pre-populated a README/LICENSE commit
        //
        // TAGGING A RELEASE (run after each confirmed working version):
        //   git tag v0.X
        //   git push origin v0.X              ← tags must be pushed separately from commits
        //
        // ROLLBACK A FILE (restore Program.cs to a previous snapshot):
        //   git log --oneline                 ← find the commit hash you want
        //   git checkout <hash> -- Program.cs ← restore just that file
        // ====================================================================
        private static void TakeVersionSnapshot()
        {
            Console.Clear();
            Console.ForegroundColor = ConsoleColor.Cyan;
            Console.WriteLine("\n  [ SIFTLOG VERSION SNAPSHOT ]");
            Console.ResetColor();

            string projectDir = AppDomain.CurrentDomain.BaseDirectory;
            string? gitRoot = FindGitRoot(projectDir);

            if (gitRoot == null)
            {
                Console.ForegroundColor = ConsoleColor.Yellow;
                Console.WriteLine("  > No git repository detected.");
                Console.WriteLine("  > To enable versioning, open PowerShell in your project folder and run:");
                Console.WriteLine("    git init");
                Console.WriteLine("    git add .");
                Console.WriteLine("    git commit -m \"Initial commit\"");
                Console.WriteLine("  > See the Build Audit section in Program.cs comments for the full sequence.");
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
                    RunGitCommand(gitRoot, "add -A");
                    RunGitCommand(gitRoot, $"commit -m \"{message}\"");

                    Console.ForegroundColor = ConsoleColor.Green;
                    Console.WriteLine("  > Snapshot committed successfully.");
                    Console.ResetColor();
                    Console.WriteLine("\n  Recent Snapshots:");
                    RunGitCommandWithOutput(gitRoot, "log --oneline -5");
                    Console.WriteLine();
                    Console.ForegroundColor = ConsoleColor.DarkGray;
                    Console.WriteLine("  TIP: To push to GitHub: git push");
                    Console.WriteLine("  TIP: To tag a release:  git tag v0.X && git push origin v0.X");
                    Console.ResetColor();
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
                CreateNoWindow = false,
                RedirectStandardOutput = false
            };
            var p = Process.Start(psi);
            p?.WaitForExit();
        }

        // ====================================================================
        // GOOGLE DOCS SETUP (GUIDED OAUTH FLOW)
        // ====================================================================
        private static async Task RunGoogleDriveSetup()
        {
            Console.Clear();
            Console.ForegroundColor = ConsoleColor.Blue;
            Console.WriteLine(@"
  ╔══════════════════════════════════════════════════════════════╗
  ║           SIFTLOG GOOGLE DOCS INTEGRATION SETUP              ║
  ╚══════════════════════════════════════════════════════════════╝");
            Console.ResetColor();

            if (GoogleDriveAuthorized)
            {
                Console.ForegroundColor = ConsoleColor.Green;
                Console.WriteLine("  ✓ Google Docs is already authorized for this session.");
                Console.ResetColor();
                Console.WriteLine("\n  Press any key to return...");
                Console.ReadKey();
                return;
            }

            Console.WriteLine("\n  This wizard sets up OAuth2 access to your Google Drive/Docs.");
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
            Console.ForegroundColor = ConsoleColor.Cyan;
            Console.WriteLine("    dotnet add package Google.Apis.Drive.v3");
            Console.WriteLine("    dotnet add package Google.Apis.Auth");
            Console.ResetColor();
            Console.WriteLine();
            Console.WriteLine("  ── STEP 5: ACTIVATE THE CODE ────────────────────────────────");
            Console.WriteLine("  In Program.cs, uncomment the three Google.Apis using statements");
            Console.WriteLine("  at the top, then uncomment the AuthenticateGoogleDriveAsync() block.");

            if (!File.Exists(GoogleCredentialsFile))
            {
                Console.ForegroundColor = ConsoleColor.DarkYellow;
                Console.WriteLine("\n  ⚠  credentials.json not found yet. Complete Steps 1-3 above first.");
                Console.ResetColor();
            }
            else
            {
                Console.ForegroundColor = ConsoleColor.Green;
                Console.WriteLine("\n  ✓  credentials.json detected. Steps 1-3 appear complete.");
                Console.ResetColor();
                Console.WriteLine("  > Complete Steps 4-5, re-run Siftlog and press 'G' to authorize.");
                Console.ForegroundColor = ConsoleColor.DarkGray;
                Console.WriteLine("  (OAuth activation stub — uncomment when packages are installed)");
                Console.ResetColor();
            }

            await Task.Delay(100);
            Console.WriteLine("\n  Press any key to return to Dashboard...");
            Console.ReadKey();
        }

        // ====================================================================
        // GOOGLE DOCS AUTHENTICATION (STUBBED — activate when packages installed)
        // ====================================================================
        // Uncomment the block below after:
        //   dotnet add package Google.Apis.Drive.v3
        //   dotnet add package Google.Apis.Auth
        // And uncomment the three using statements near the top of the file.
        // ====================================================================
        private static async Task<object?> AuthenticateGoogleDriveAsync()
        {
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
            await Task.Delay(10);
            return null;
        }

        private static void CheckGoogleDriveStatus()
        {
            string tokenDir = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "Siftlog");
            string tokenFile = Path.Combine(tokenDir, "Google.Apis.Auth.OAuth2.Responses");
            GoogleDriveAuthorized = File.Exists(tokenFile) && File.Exists(GoogleCredentialsFile);
        }

        // ====================================================================
        // SSH TUNNEL DAEMON (Pinggy with localhost.run fallback)
        // ====================================================================
        // HOW IT WORKS: A reverse SSH tunnel connects FROM your machine TO a
        // public relay server (Pinggy). The relay forwards internet traffic back
        // to your local port 5000, making the Cathedral visible worldwide without
        // opening your router firewall.
        //
        // PINGGY FREE TIER: Random URL each session (https://XXXX.a.free.pinggy.link)
        // Relay runs on port 443 (HTTPS) to bypass corporate firewalls.
        //
        // URL CAPTURE FIX (v0.2): Pinggy outputs its URL to STDERR mixed with
        // ANSI color codes. We strip ANSI codes then try 5 URL patterns in order.
        //
        // SHUTDOWN FIX (v0.3): SshTunnelProcess is now a class-level field so
        // the Ctrl+C handler registered in Main() can kill it cleanly.
        // ====================================================================
        private static void StartSshTunnel()
        {
            try
            {
                foreach (var pr in Process.GetProcessesByName("ssh"))
                    try { pr.Kill(); } catch { }

                Thread.Sleep(500);

                Console.ForegroundColor = ConsoleColor.DarkGray;
                Console.WriteLine("\n  [TUNNEL] Establishing Pinggy gateway... (10-20 seconds)");
                Console.ResetColor();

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

                // Store in class-level field so Ctrl+C handler can reach it.
                SshTunnelProcess = Process.Start(psi);
                if (SshTunnelProcess == null)
                {
                    TunnelUrl = "Gateway Offline — SSH process failed to start.";
                    return;
                }

                void DataHandler(string? raw)
                {
                    if (string.IsNullOrWhiteSpace(raw)) return;
                    string clean = Regex.Replace(raw, @"\x1b\[[0-9;]*[mGKH]", "").Trim();

                    string[] urlPatterns = {
                        @"https?://[a-zA-Z0-9\-]+\.a\.free\.pinggy\.link[^\s]*",
                        @"https?://[a-zA-Z0-9\-]+\.pinggy\.[^\s]+",
                        @"https?://[a-zA-Z0-9\-]+\.lhr\.life[^\s]*",
                        @"https?://[^\s]*pinggy[^\s]*",
                        @"https?://[^\s]+"
                    };

                    foreach (var pattern in urlPatterns)
                    {
                        var m = Regex.Match(clean, pattern);
                        if (m.Success && m.Value.Length > 10)
                        {
                            TunnelUrl = m.Value;
                            Console.ForegroundColor = ConsoleColor.Green;
                            Console.WriteLine($"\n  [GATEWAY LIVE] ✓ {TunnelUrl}");
                            Console.WriteLine("  [GATEWAY TIP] Share this URL — it works anywhere on the internet!");
                            Console.ResetColor();
                            return;
                        }
                    }

                    if (clean.Length > 3 && !clean.Contains("Warning"))
                    {
                        Console.ForegroundColor = ConsoleColor.DarkGray;
                        Console.WriteLine($"  [TUNNEL TRACE] {clean}");
                        Console.ResetColor();
                    }
                }

                SshTunnelProcess.OutputDataReceived += (s, e) => DataHandler(e.Data);
                SshTunnelProcess.ErrorDataReceived += (s, e) => DataHandler(e.Data);
                SshTunnelProcess.BeginOutputReadLine();
                SshTunnelProcess.BeginErrorReadLine();

                int waitCount = 0;
                while (TunnelUrl == "Awaiting Ignition..." && waitCount < 60)
                {
                    Thread.Sleep(500);
                    waitCount++;
                }

                if (TunnelUrl == "Awaiting Ignition...")
                {
                    Console.ForegroundColor = ConsoleColor.Yellow;
                    Console.WriteLine("  [TUNNEL] Pinggy URL not detected within 30s. Trying localhost.run...");
                    Console.ResetColor();
                    try { SshTunnelProcess.Kill(); } catch { }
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
        // Free, no-account-required SSH relay. URL format: https://xxxx.lhr.life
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

                SshTunnelProcess = Process.Start(psi);
                if (SshTunnelProcess == null) return;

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

                SshTunnelProcess.OutputDataReceived += (s, e) => Handler(e.Data);
                SshTunnelProcess.ErrorDataReceived += (s, e) => Handler(e.Data);
                SshTunnelProcess.BeginOutputReadLine();
                SshTunnelProcess.BeginErrorReadLine();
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
        // Generates an Ed25519 SSH keypair in ~/.ssh/ if one doesn't exist.
        // Ed25519 is preferred over RSA: faster, smaller, equally secure.
        // The -N "" flag sets an empty passphrase so the tunnel runs unattended.
        // ====================================================================
        private static void CheckTunnelStatus()
        {
            string sshDir = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), ".ssh");
            TunnelHandshakeComplete = File.Exists(Path.Combine(sshDir, "id_ed25519"));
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

            if (!Directory.Exists(sshDir))
            {
                Directory.CreateDirectory(sshDir);
                Console.WriteLine($"  > Created directory: {sshDir}");
            }

            if (!File.Exists(keyPath))
            {
                try
                {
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
                        Console.WriteLine($"  > Private key: {keyPath}");
                        Console.WriteLine($"  > Public key:  {keyPath}.pub");
                        Console.ResetColor();
                    }
                    else
                    {
                        Console.ForegroundColor = ConsoleColor.DarkRed;
                        Console.WriteLine("  > ssh-keygen failed. Is OpenSSH installed?");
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
            // CHANGE 4 OF 4: Updated description to match requested wording.
            Console.WriteLine("  Aggregate text documents (.txt, .vim, .md, .rtf, .pdf, .doc,");
            Console.WriteLine("  .docx, and Google Docs) into a readable reverse-chronological");
            Console.WriteLine("  stream. Serve by browser to any device. Break out to each");
            Console.WriteLine("  document via hyperlink.");
            Console.WriteLine("  ─────────────────────────────────────────────────────────────");
            Console.ResetColor();
        }

        // ====================================================================
        // FRONT-END: HTML CATHEDRAL (MAIN BLOG FEED)
        // ====================================================================
        private static string GenerateCathedralUI(List<string> dirs)
        {
            var files = new List<string>();
            string[] exts = { ".txt", ".md", ".doc", ".docx", ".pdf", ".rtf", ".vim", ".log" };
            var options = new EnumerationOptions { IgnoreInaccessible = true, RecurseSubdirectories = true };

            foreach (var dir in dirs.Where(Directory.Exists))
            {
                var found = Directory.EnumerateFiles(dir, "*.*", options)
                    .Where(f => exts.Contains(Path.GetExtension(f).ToLower()));
                files.AddRange(found);
            }

            files = files.Distinct(StringComparer.OrdinalIgnoreCase).ToList();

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
                    string cardId = Math.Abs(f.GetHashCode()).ToString();
                    string preview = ExtractContent(f, isPreview: true);
                    string lastMod = "";
                    try { lastMod = new FileInfo(f).LastWriteTime.ToString("MMM dd yyyy"); } catch { }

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
        // CSS variable guide — edit these to retheme the entire Cathedral:
        //   --bg        page background
        //   --text      primary body text
        //   --accent    links, buttons, badges
        //   --card      card background
        //   --border    card and panel borders
        //   --tag-bg    muted badge backgrounds
        //   --tag-text  muted badge text
        //   --success   green (gateway live, date badges)
        // ====================================================================
        private static string GetCSS() => @"
            :root {
                --bg: #f8fafc; --text: #0f172a; --accent: #2563eb; --accent-hover: #1d4ed8;
                --card: #ffffff; --border: #e2e8f0; --tag-bg: #f1f5f9; --tag-text: #475569;
                --success: #16a34a;
            }
            *, *::before, *::after { box-sizing: border-box; }
            body { background: var(--bg); color: var(--text); font-family: 'Segoe UI', 'Helvetica Neue', system-ui, sans-serif; margin: 0; line-height: 1.65; font-size: 16px; }
            .nav { background: #fff; padding: 28px 10%; border-bottom: 4px solid var(--accent); box-shadow: 0 4px 20px rgba(0,0,0,0.06); }
            .nav h1 { margin: 0 0 14px 0; font-size: 34px; font-weight: 900; letter-spacing: -1.5px; color: var(--text); }
            .network-panel { display: flex; flex-wrap: wrap; gap: 20px; font-family: 'Consolas', monospace; font-size: 13px; color: #334155; background: var(--tag-bg); padding: 12px 16px; border-radius: 8px; border: 1px solid var(--border); margin-bottom: 12px; }
            .network-panel a { color: var(--accent); text-decoration: none; }
            .network-panel a:hover { text-decoration: underline; }
            .gateway-url { color: var(--accent); font-weight: bold; }
            .gateway-url a { color: var(--success); }
            .status { font-size: 11px; font-weight: 800; color: #64748b; text-transform: uppercase; letter-spacing: 0.5px; margin-bottom: 14px; }
            .mapped-folders { font-size: 13px; color: #475569; border-top: 1px dashed var(--border); padding-top: 12px; }
            .mapped-folders strong { color: var(--text); display: block; margin-bottom: 8px; }
            .folder-list { display: flex; flex-wrap: wrap; gap: 8px; }
            .folder-badge { background: #e2e8f0; padding: 4px 12px; border-radius: 20px; font-family: 'Consolas', monospace; font-size: 12px; color: var(--tag-text); white-space: nowrap; overflow: hidden; text-overflow: ellipsis; max-width: 320px; }
            .main { max-width: 960px; margin: 45px auto; padding: 0 24px; }
            .card { background: var(--card); border: 1px solid var(--border); border-radius: 16px; padding: 40px 48px; margin-bottom: 32px; box-shadow: 0 2px 12px rgba(0,0,0,0.04); transition: box-shadow 0.2s ease; }
            .card:hover { box-shadow: 0 6px 24px rgba(0,0,0,0.08); }
            .title { font-size: 26px; color: var(--accent); text-decoration: none; font-weight: 800; display: block; line-height: 1.25; margin-bottom: 4px; }
            .title:hover { color: var(--accent-hover); text-decoration: underline; }
            .badge-container { display: flex; flex-wrap: wrap; gap: 8px; margin: 14px 0 24px 0; align-items: center; }
            .badge { font-family: 'Consolas', monospace; font-size: 12px; padding: 5px 10px; border-radius: 6px; font-weight: 700; }
            .badge.type { background: var(--accent); color: white; }
            .badge.dir { background: var(--tag-bg); color: var(--tag-text); border: 1px solid var(--border); }
            .badge.date { background: #ecfdf5; color: var(--success); border: 1px solid #bbf7d0; }
            .preview, .full { white-space: pre-wrap; word-wrap: break-word; font-family: 'Consolas', monospace; font-size: 14px; color: #334155; line-height: 1.7; }
            .preview { max-height: 380px; overflow: hidden; position: relative; -webkit-mask-image: linear-gradient(to bottom, black 60%, transparent 100%); mask-image: linear-gradient(to bottom, black 60%, transparent 100%); }
            .preview.open { max-height: none; -webkit-mask-image: none; mask-image: none; }
            .expand-btn { margin-top: 20px; color: var(--accent); font-weight: 800; cursor: pointer; font-size: 13px; text-transform: uppercase; letter-spacing: 0.5px; border-top: 1px dashed var(--border); padding-top: 14px; user-select: none; }
            .expand-btn:hover { color: var(--accent-hover); }
            .btn { text-decoration: none; color: var(--accent); border: 2px solid var(--accent); padding: 8px 18px; border-radius: 8px; float: right; font-weight: 800; font-size: 13px; transition: all 0.2s; }
            .btn:hover { background: var(--accent); color: white; }
            .card.full { max-width: 100%; }
            .empty-state { text-align: center; padding: 80px 40px; color: var(--tag-text); }
            .empty-state h2 { font-size: 28px; margin-bottom: 16px; }
            .preview h1, .preview h2, .preview h3, .full h1, .full h2, .full h3 { font-family: 'Segoe UI', system-ui, sans-serif; }
            .preview a, .full a { color: var(--accent); }
            .preview code, .full code { background: var(--tag-bg); padding: 2px 6px; border-radius: 4px; font-family: 'Consolas', monospace; font-size: 0.9em; }
            .preview blockquote, .full blockquote { border-left: 4px solid var(--accent); margin: 0; padding-left: 16px; color: var(--tag-text); }
            @media (max-width: 768px) { .nav { padding: 20px 5%; } .main { padding: 0 16px; } .card { padding: 24px; } .network-panel { flex-direction: column; gap: 8px; } }
        ";

        // ====================================================================
        // UTILITY: LOCAL IP ADDRESS
        // ====================================================================
        private static string GetLocalIPAddress()
        {
            try
            {
                var host = Dns.GetHostEntry(Dns.GetHostName());
                foreach (var ip in host.AddressList)
                    if (ip.AddressFamily == AddressFamily.InterNetwork) return ip.ToString();
            }
            catch { }
            return "Local IP Not Found";
        }

        // ====================================================================
        // UTILITY: FOLDER PICKER
        // ====================================================================
        // CHANGE 1 OF 4: Replaced FolderBrowserDialog with OpenFileDialog workaround.
        //
        // WHY: The Windows FolderBrowserDialog only shows folders — you cannot see
        // the files inside a folder while navigating the picker GUI. This is a
        // hard limitation of that dialog class.
        //
        // FIX: OpenFileDialog with ValidateNames=false + CheckFileExists=false
        // lets the user type or navigate to a folder path and press Open, while
        // the right-hand pane shows all files inside the current folder. This is
        // a well-known Windows API workaround used by many professional tools.
        //
        // HOW TO USE IT: Navigate into the folder you want to add (the files
        // inside it will be visible in the right pane for reference), then press
        // Open or hit Enter. The folder path is extracted from the dialog result.
        //
        // The dialog title reads "Navigate into your folder, then press Open"
        // so the user understands the interaction model.
        // ====================================================================
        private static string? GetFolderViaPicker()
        {
            string? path = null;
            var thread = new Thread(() =>
            {
                // OpenFileDialog is normally a file picker, but with these flags
                // it becomes a folder-aware picker that shows files as you browse.
                using var dialog = new OpenFileDialog
                {
                    // Title shown in the dialog window's title bar.
                    Title = "Navigate INTO your folder so you can see its files, then press Open",

                    // ValidateNames = false: allows typing/selecting a folder path
                    // without requiring an actual filename at the end.
                    ValidateNames = false,

                    // CheckFileExists = false: don't error if the "filename" is
                    // actually a folder path with no file selected.
                    CheckFileExists = false,

                    // CheckPathExists = true (default): still validates the path exists.

                    // FileName is a placeholder that tells Windows this is a folder
                    // selection. The user will see "Folder Selection" in the filename
                    // box — they can ignore it and just navigate + press Open.
                    FileName = "Folder Selection"
                };

                if (dialog.ShowDialog() == DialogResult.OK)
                {
                    // The dialog returns the full path including our placeholder filename.
                    // Strip the filename to get just the directory path.
                    path = Path.GetDirectoryName(dialog.FileName);
                }
            });

            thread.SetApartmentState(ApartmentState.STA); // Required for all COM dialogs
            thread.Start();
            thread.Join();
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
            Console.Write("\r" + new string(' ', 30) + "\r");
            Console.CursorVisible = true;
        }

        // ====================================================================
        // CONTENT EXTRACTION ENGINE
        // ====================================================================
        // Routes each file type to the correct NuGet parser:
        //   .md   → Markdig (HTML output, renders formatted)
        //   .docx → DocumentFormat.OpenXml (InnerText extraction)
        //   .doc  → OpenMcdf (binary stream, ASCII filter)
        //   .pdf  → PdfPig (page-by-page text)
        //   .rtf  → RtfPipe (HTML output)
        //   rest  → Plain text (UTF-8 with Latin-1 fallback)
        //
        // isPreview=true  → truncate to 2500 chars for the main feed cards
        // isPreview=false → full content for the single-document viewer
        //
        // FUTURE: When Google Docs integration is active, add a case here for
        // paths beginning with "gdrive://" that calls the Drive API export.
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
                        var pipeline = new MarkdownPipelineBuilder().UseAdvancedExtensions().Build();
                        content = Markdown.ToHtml(File.ReadAllText(path), pipeline);
                        break;

                    case ".docx":
                        using (var doc = WordprocessingDocument.Open(path, isEditable: false))
                        {
                            string raw = doc.MainDocumentPart?.Document?.Body?.InnerText ?? "";
                            content = HttpUtility.HtmlEncode(raw);
                        }
                        break;

                    case ".doc":
                        using (var cf = new CompoundFile(path))
                        {
                            var stream = cf.RootStorage.GetStream("WordDocument");
                            byte[] data = stream.GetData();
                            string raw = Encoding.ASCII.GetString(
                                data.Where(b => (b >= 32 && b <= 126) || b == 10 || b == 13).ToArray());
                            content = HttpUtility.HtmlEncode(raw);
                        }
                        break;

                    case ".pdf":
                        using (var pdf = PdfDocument.Open(path))
                        {
                            content = HttpUtility.HtmlEncode(
                                string.Join("\n\n— Page Break —\n\n",
                                    pdf.GetPages().Select(p => p.Text)));
                        }
                        break;

                    case ".rtf":
                        content = RtfPipe.Rtf.ToHtml(File.ReadAllText(path));
                        break;

                    default:
                        string rawText;
                        try { rawText = File.ReadAllText(path, Encoding.UTF8); }
                        catch { rawText = File.ReadAllText(path, Encoding.Latin1); }
                        content = HttpUtility.HtmlEncode(rawText);
                        break;
                }

                if (isPreview && content.Length > 2500)
                    return content.Substring(0, 2500) + "\n\n<em>... [truncated — click title or EXPAND to read more]</em>";

                return content;
            }
            catch (Exception ex)
            {
                return $"<em style='color:#f87171'>[Could not read document: {HttpUtility.HtmlEncode(ex.Message)}]</em>";
            }
        }
    }
}

/* ============================================================================
 * AGENTIC BUILD LOOP — STRATEGY NOTES
 * ============================================================================
 * OPTION A: Watch.ps1 (zero install)
 *   Watches Program.cs for saves, auto-runs dotnet build, reports errors.
 *   Delivered alongside this file. Run: .\Watch.ps1 or .\Watch.ps1 -AutoRun
 *
 * OPTION B: Claude Code (Anthropic CLI agent)
 *   Reads code, runs builds, fixes errors, repeats until clean.
 *   Install: npm install -g @anthropic-ai/claude-code
 *   Usage: `claude` in your project directory.
 *
 * OPTION C: Aider (third-party agentic tool)
 *   aider.chat — works well with Claude Sonnet as backend.
 *   Usage: aider Program.cs
 * ============================================================================
 */