/* ============================================================================
 * ███████╗██╗███████╗████████╗██╗      ██████╗  ██████╗ 
 * ██╔════╝██║██╔════╝╚══██╔══╝██║     ██╔═══██╗██╔════╝ 
 * ███████╗██║█████╗     ██║   ██║     ██║   ██║██║  ███╗
 * ╚════██║██║██╔══╝     ██║   ██║     ██║   ██║██║   ██║
 * ███████║██║██║        ██║   ███████╗╚██████╔╝╚██████╔╝
 * ╚══════╝╚═╝╚═╝        ╚═╝   ╚══════╝ ╚═════╝  ╚═════╝ 
 * ============================================================================
 * SIFTLOG CATHEDRAL - THE "VIBEATRONIC" MASTER BUILD
 * ============================================================================
 * LEAD ARCHITECT : Paul Gydos (paul@gydos.org)
 * SYSTEM ASSISTANT: Gemini (The Silicon Peer)
 * * [ MISSION STATEMENT & UTILITY ]
 * Siftlog Cathedral is about easily viewing and reading what you have composed 
 * and collected across various folders, local drives, and eventually Google Drive. 
 * It takes your personal .txt, .vim, .md, .rtf, .pdf, .doc, and .docx documents 
 * and presents them in a uniform, reverse-chronological blog format. It allows 
 * you to see your composite digital life in one stream, with the ability to 
 * break out into individual documents via hyperlinks.
 * * [ UNDERLYING TECHNOLOGIES & DEPENDENCIES ]
 * - Runtime: .NET 10.0-windows (Enables advanced File Dialogs)
 * - Server: ASP.NET Core Kestrel (Lightweight web hosting)
 * - Markdig (v0.40.0): Parses Markdown (.md) into beautiful HTML.
 * - OpenMcdf (v2.3.1): Safely bypasses NPOI to read legacy binary (.doc) streams.
 * - DocumentFormat.OpenXml (v3.5.1): Microsoft's official SDK for modern .docx.
 * - PdfPig (v0.1.10): High-fidelity PDF text extraction.
 * - RtfPipe (v2.0.7677.4303): Translates Rich Text Format into web-safe HTML.
 * - SSH / Pinggy: Secures a reverse-tunnel to expose the local server globally.
 * * [ BUILD AUDIT ]
 * To establish this environment from scratch, the following CLI sequence was used:
 * > dotnet new web
 * > dotnet add package DocumentFormat.OpenXml
 * > dotnet add package Markdig
 * > dotnet add package OpenMcdf
 * > dotnet add package PdfPig
 * > dotnet add package RtfPipe
 * > dotnet run
 * * [ PENDING ENHANCEMENTS & ROADMAP ]
 * (Stored here so the team doesn't lose track of these ideas)
 * - FEATURE: "Search Bar" at the top of the Cathedral to filter by keywords.
 * - FEATURE: "Metadata Footer" on cards showing File Size (KB) and Word Count.
 * - FEATURE: "Auto-Launch Gateway" to email the tunnel link on startup.
 * - FEATURE: "QR Code Generator" in the console so phones can scan the tunnel URL.
 * ============================================================================
 */

using System;
using System.IO;
using System.Text;
using System.Linq;
using System.Web;
using System.Text.Json;
using System.Diagnostics;
using System.Threading;
using System.Threading.Tasks;
using System.Collections.Generic;
using System.Net;
using System.Net.Sockets;
using Microsoft.AspNetCore.Builder;
using Microsoft.AspNetCore.Hosting;
using Microsoft.AspNetCore.Http;
using Microsoft.Extensions.Hosting;
using Microsoft.Extensions.Logging; // Added for logging suppression
using System.Windows.Forms;
using System.Text.RegularExpressions;

// Nuget Package Imports
using Markdig;
using DocumentFormat.OpenXml.Packaging;
using UglyToad.PdfPig;
using OpenMcdf;

namespace Siftlog
{
    class Program
    {
        // ====================================================================
        // GLOBAL SYSTEM STATE (Variables that track the application's heartbeat)
        // ====================================================================
        private static List<string> TargetDirectories = new List<string>();
        private static readonly string SettingsFile = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "siftlog_settings.json");
        private static string TunnelUrl = "Awaiting Ignition...";
        private static string LastSiftedTime = "Pending...";
        private static bool IsProcessing = false;
        private static bool TunnelHandshakeComplete = false;

        [STAThread] // Required attribute to allow Windows Forms components (like the Folder Picker) to run on the main thread.
        static async Task Main(string[] args)
        {
            // Prepare the console to render our ASCII art and spinner symbols without breaking
            Console.OutputEncoding = Encoding.UTF8;
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);

            // Check if we have previously generated our SSH keypair for the tunnel
            CheckTunnelStatus();

            // ----------------------------------------------------------------
            // 1. DATA PERSISTENCE: Loading previously selected folders
            // ----------------------------------------------------------------
            if (File.Exists(SettingsFile))
            {
                try { 
                    var json = File.ReadAllText(SettingsFile);
                    var paths = JsonSerializer.Deserialize<List<string>>(json);
                    if (paths != null) TargetDirectories.AddRange(paths.Distinct());
                } catch { /* Silent fail if the JSON is tampered with or corrupt */ }
            }

            // ----------------------------------------------------------------
            // 2. MISSION CONTROL INTERFACE: The Main CLI Loop
            // ----------------------------------------------------------------
            bool launch = false;
            while (!launch)
            {
                PrintDashboard();
                
                // Section: Existing Files/Folders
                Console.ForegroundColor = ConsoleColor.Yellow;
                Console.WriteLine("\n  [ ACTIVE SEDIMENT SOURCES ]");
                Console.ResetColor();
                if (!TargetDirectories.Any()) 
                {
                    Console.WriteLine("  > List is empty. Siftlog requires raw materials. Press 'A' to map a folder.");
                }
                else 
                { 
                    for (int i = 0; i < TargetDirectories.Count; i++) 
                        Console.WriteLine($"  [{i + 1}] {TargetDirectories[i]}"); 
                }

                // Section: Tunnel Diagnostics
                Console.ForegroundColor = ConsoleColor.Magenta;
                Console.WriteLine("\n  [ TUNNELING STATUS ]");
                Console.ResetColor();
                if (TunnelHandshakeComplete)
                    Console.WriteLine("  > Handshake Prime: SSH Keys generated. Gateway is ready for ignition.");
                else
                    Console.WriteLine("  > Handshake Missing: Press 'T' to generate credentials for global access.");

                // Main Menu Controls
                Console.WriteLine("\n  [A] Add Folder  |  [R] Remove Index  |  [C] Clear All");
                Console.WriteLine("  [T] Setup Tunnel Handshake");
                Console.WriteLine("  [ENTER] Ignite the Cathedral");
                Console.Write("\n  Awaiting Command: ");
                
                var key = Console.ReadKey(true).Key;
                
                if (key == ConsoleKey.A) { 
                    string? p = GetFolderViaPicker(); 
                    if (!string.IsNullOrEmpty(p)) { TargetDirectories.Add(p); SaveSettings(); } 
                }
                else if (key == ConsoleKey.R) {
                    Console.Write("\n  Index to Remove: ");
                    if (int.TryParse(Console.ReadLine(), out int idx) && idx > 0 && idx <= TargetDirectories.Count) { 
                        TargetDirectories.RemoveAt(idx - 1); 
                        SaveSettings(); 
                    }
                }
                else if (key == ConsoleKey.C) { TargetDirectories.Clear(); SaveSettings(); }
                else if (key == ConsoleKey.T) { SetupTunnelHandshake(); } // Automated Tunnel Setup
                else if (key == ConsoleKey.Enter && TargetDirectories.Any()) launch = true;
            }

            // ----------------------------------------------------------------
            // 3. BACKGROUND SERVICES IGNITION
            // ----------------------------------------------------------------
            // Launch the SSH tunnel in a separate thread so it doesn't block the web server
            if (TunnelHandshakeComplete) _ = Task.Run(() => StartSshTunnel());

            // ----------------------------------------------------------------
            // 4. WEB SERVER (KESTREL) CONFIGURATION
            // ----------------------------------------------------------------
            var builder = WebApplication.CreateBuilder(args);
            
            // MODIFICATION: Silence Kestrel's standard HTTP info logs to keep the console clean for SSH outputs
            builder.Logging.SetMinimumLevel(LogLevel.Warning);

            // Listen on Any IP (0.0.0.0) so it's accessible via Localhost AND your Local Wi-Fi network
            builder.WebHost.UseKestrel(opts => opts.ListenAnyIP(5000));
            var app = builder.Build();

            // ROUTE: THE MAIN CATHEDRAL (Blog Feed)
            app.MapGet("/", async (context) => {
                IsProcessing = true;
                LastSiftedTime = DateTime.Now.ToString("dddd, MMM dd yyyy @ HH:mm:ss tt");
                _ = Task.Run(() => RunVisualSpinner()); // Console feedback
                
                try {
                    string html = GenerateCathedralUI(TargetDirectories);
                    context.Response.ContentType = "text/html; charset=utf-8";
                    await context.Response.WriteAsync(html);
                }
                catch (Exception ex) {
                    await context.Response.WriteAsync($"<div style='color:red; padding:20px;'><h3>Engine Error</h3>{ex.Message}</div>");
                }
                finally { IsProcessing = false; }
            });

            // ROUTE: THE READING ROOM (Single Document View)
            app.MapGet("/view", async (context) => {
                string? path = context.Request.Query["path"];
                if (string.IsNullOrEmpty(path)) return;
                
                // Extract without the 2500 character truncation (isPreview = false)
                string body = ExtractContent(path, false); 
                context.Response.ContentType = "text/html; charset=utf-8";
                await context.Response.WriteAsync(GenerateViewerUI(path, body));
            });

            // ----------------------------------------------------------------
            // 5. LIFTOFF
            // ----------------------------------------------------------------
            string localIp = GetLocalIPAddress();
            Console.WriteLine("\n  =======================================================");
            Console.WriteLine($"  [SYSTEM]: Engine active. Serving from Localhost:5000");
            Console.WriteLine($"  [NETWORK]: Available on local Wi-Fi at http://{localIp}:5000");
            Console.WriteLine("  =======================================================\n");
            
            await app.StartAsync();
            
            // Auto-launch the finished web page in the default Windows browser
            Process.Start(new ProcessStartInfo("http://localhost:5000") { UseShellExecute = true });
            
            // Keeps the console alive indefinitely
            await app.WaitForShutdownAsync(); 
        }

        // ====================================================================
        // THE GOOGLE CLOUD OAUTH INTEGRATION STUB
        // ====================================================================
        /*
         * FUTURE ROADMAP: Google Drive / Google Docs Integration
         * * Once the project scales to include cloud data, this section will parse 
         * the manually generated JSON credentials (e.g., credentials.json from GCP)
         * to authorize the Google Drive API v3. 
         * * Dependencies to add later:
         * > dotnet add package Google.Apis.Drive.v3
         * > dotnet add package Google.Apis.Auth
         */
        private static async Task AuthenticateGoogleDocsFlow()
        {
            // DUMMY IMPLEMENTATION FOR FUTURE TEAM USE
            Console.WriteLine("  [GOOGLE OAUTH]: Initializing Auth Flow...");
            // 1. Load the JSON credentials from the project root.
            // string credPath = "credentials.json";
            // 2. Request Scopes (Drive.Readonly).
            // 3. Initiate GoogleWebAuthorizationBroker to handle the token.
            // 4. Return the authorized DriveService object.
            await Task.Delay(100); 
        }

        // ====================================================================
        // AUTOMATED TUNNEL SETUP (The Handshake Fix)
        // ====================================================================
        private static void CheckTunnelStatus()
        {
            string sshDir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), ".ssh");
            string keyPath = Path.Combine(sshDir, "id_ed25519");
            TunnelHandshakeComplete = File.Exists(keyPath);
        }

        private static void SetupTunnelHandshake()
        {
            Console.Clear();
            Console.WriteLine("\n  [ SIFTLOG SECURITY HANDSHAKE ]");
            Console.WriteLine("  Generating cryptographic identity for Pinggy Gateway...\n");

            string sshDir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), ".ssh");
            string keyPath = Path.Combine(sshDir, "id_ed25519");

            if (!File.Exists(keyPath))
            {
                try {
                    // Automates: ssh-keygen -t ed25519 -N "" -f "$HOME\.ssh\id_ed25519"
                    var psi = new ProcessStartInfo("ssh-keygen", $"-t ed25519 -N \"\" -f \"{keyPath}\"")
                    { UseShellExecute = false, CreateNoWindow = true };
                    var proc = Process.Start(psi);
                    proc?.WaitForExit();
                    Console.WriteLine("  > SSH Keypair generated successfully.");
                }
                catch (Exception ex) { Console.WriteLine($"  > Keygen failed: {ex.Message}"); return; }
            }
            else { Console.WriteLine("  > SSH Keypair already exists. Skipping generation."); }

            Console.WriteLine("  > System is now primed. The tunnel will connect automatically upon ignition.");
            TunnelHandshakeComplete = true;
            Console.WriteLine("\n  Press any key to return to Dashboard...");
            Console.ReadKey();
        }

        // ====================================================================
        // UTILITY METHODS
        // ====================================================================

        // Gets the 192.168.x.x address for local network viewing
        private static string GetLocalIPAddress()
        {
            var host = Dns.GetHostEntry(Dns.GetHostName());
            foreach (var ip in host.AddressList) {
                if (ip.AddressFamily == AddressFamily.InterNetwork) { return ip.ToString(); }
            }
            return "Local IP Not Found";
        }

        // Windows Forms interop to pop open a native folder selection GUI
        private static string? GetFolderViaPicker()
        {
            string? path = null;
            var t = new Thread(() => {
                using var f = new FolderBrowserDialog { Description = "Select a Sediment Source for the Cathedral." };
                if (f.ShowDialog() == DialogResult.OK) path = f.SelectedPath;
            });
            t.SetApartmentState(ApartmentState.STA); // Essential for COM dialogs
            t.Start(); t.Join();
            return path;
        }

        private static void SaveSettings() => File.WriteAllText(SettingsFile, JsonSerializer.Serialize(TargetDirectories));

        // Console eye-candy indicating the backend is parsing files
        private static void RunVisualSpinner() { 
            string[] s = {"|","/","-","\\"}; int i=0; 
            while(IsProcessing) { Console.Write($"\r  [SIFTING SEDIMENT] {s[i++%4]}"); Thread.Sleep(100); } 
            Console.Write("\r" + new string(' ', 40) + "\r"); 
        }

        // ====================================================================
        // PARSING & EXTRACTION (The Core Logic)
        // ====================================================================
        private static string ExtractContent(string path, bool isPreview)
        {
            if (!File.Exists(path)) return "Error: File moved or deleted.";
            string ext = Path.GetExtension(path).ToLower();
            try {
                string content = "";
                
                // Route to the appropriate Nuget parser based on extension
                if (ext == ".md") content = Markdown.ToHtml(File.ReadAllText(path));
                else if (ext == ".docx") {
                    using var d = WordprocessingDocument.Open(path, false);
                    content = HttpUtility.HtmlEncode(d.MainDocumentPart?.Document?.Body?.InnerText ?? "");
                }
                else if (ext == ".doc") {
                    // OpenMcdf extracts the raw byte stream from the Microsoft Compound File format
                    using var cf = new CompoundFile(path);
                    var stream = cf.RootStorage.GetStream("WordDocument");
                    var data = stream.GetData();
                    // Filters out garbage binary, keeping readable ASCII
                    content = HttpUtility.HtmlEncode(Encoding.ASCII.GetString(data.Where(b => b >= 32 && b <= 126 || b == 10 || b == 13).ToArray()));
                }
                else if (ext == ".pdf") {
                    using var pdf = PdfDocument.Open(path);
                    content = HttpUtility.HtmlEncode(string.Join("\n\n", pdf.GetPages().Select(p => p.Text)));
                }
                else if (ext == ".rtf") {
                    content = RtfPipe.Rtf.ToHtml(File.ReadAllText(path));
                }
                else {
                    // Fallback for .txt, .vim, .log, and any raw text format
                    content = HttpUtility.HtmlEncode(File.ReadAllText(path));
                }

                // If rendering the main blog feed, cut it off to save UI space
                if (isPreview && content.Length > 2500) return content.Substring(0, 2500) + "...";
                
                return content;
            } catch { return "[Document Encrypted, Corrupt, or In Use by System]"; }
        }

        // ====================================================================
        // THE TUNNEL DAEMON
        // ====================================================================
        private static void StartSshTunnel()
        {
            try {
                // Purge dead processes to free up the port
                foreach (var pr in Process.GetProcessesByName("ssh")) try { pr.Kill(); } catch { }

                // The -R0 flag assigns a random Pinggy port. -o ServerAliveInterval prevents timeouts.
                var psi = new ProcessStartInfo("ssh", "-p 443 -o StrictHostKeyChecking=accept-new -o ServerAliveInterval=30 -R0:localhost:5000 a.pinggy.io")
                { RedirectStandardOutput = true, RedirectStandardError = true, UseShellExecute = false, CreateNoWindow = true };
                
                var p = Process.Start(psi);
                if (p == null) return;

                // Event handler to capture the Pinggy URL output dynamically
                void DataHandler(string? d) {
                    if (string.IsNullOrWhiteSpace(d)) return;
                    
                    // MODIFICATION: Broadened Regex to catch any URL containing 'pinggy'
                    var m = Regex.Match(d, @"https?://[^\s]*pinggy[^\s]*");
                    if (m.Success) {
                        TunnelUrl = m.Value;
                        Console.ForegroundColor = ConsoleColor.Green;
                        Console.WriteLine($"\n  [GATEWAY ACTIVE]: {TunnelUrl}");
                        Console.ResetColor();
                    } 
                    // MODIFICATION: Fallback to print raw network output if Regex fails but connection is active
                    else if (d.Contains("pinggy", StringComparison.OrdinalIgnoreCase) || d.Contains("port", StringComparison.OrdinalIgnoreCase)) {
                        Console.ForegroundColor = ConsoleColor.DarkGray;
                        Console.WriteLine($"  [TUNNEL TRACE]: {d}");
                        Console.ResetColor();
                    }
                }

                p.OutputDataReceived += (s, e) => DataHandler(e.Data);
                p.ErrorDataReceived += (s, e) => DataHandler(e.Data);
                p.BeginOutputReadLine(); p.BeginErrorReadLine();
            } 
            catch { TunnelUrl = "Gateway Offline - SSH Initialization Failed."; }
        }

        // ====================================================================
        // FRONT-END GENERATION (HTML/CSS)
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
            Console.WriteLine("  SIFTLOG CATHEDRAL: The Vibeatronic Master Build");
            Console.WriteLine("  Lead Architect: Paul Gydos | Assistant: Gemini");
            Console.WriteLine("  ----------------------------------------------------------");
            // MODIFICATION: Added .rtf to the console output text
            Console.WriteLine("  Utility: Aggregate your scattered digital composite (.txt,");
            Console.WriteLine("  .vim, .md, .rtf, .pdf, .doc, .docx) into a uniform, searchable");
            Console.WriteLine("  reverse-chronological stream.");
            Console.WriteLine("  ----------------------------------------------------------");
            Console.ResetColor();
        }

        // Generates the Main Blog Feed
        private static string GenerateCathedralUI(List<string> dirs)
        {
            var files = new List<string>();
            string[] exts = {".txt", ".md", ".doc", ".docx", ".pdf", ".rtf", ".vim", ".log"};
            
            // IgnoreInaccessible is vital to prevent crashes when scanning deep Windows user directories
            var options = new EnumerationOptions { IgnoreInaccessible = true, RecurseSubdirectories = true };

            foreach (var d in dirs.Where(Directory.Exists))
            {
                var found = Directory.EnumerateFiles(d, "*.*", options)
                                     .Where(f => exts.Contains(Path.GetExtension(f).ToLower()));
                files.AddRange(found);
            }

            // MODIFICATION: Prevent duplicate entries by ensuring all paths are unique before HTML generation
            files = files.Distinct().ToList();

            // Generate HTML for each file, ordering by Write Time (Reverse Chronological)
            var cards = files.OrderByDescending(f => { try { return new FileInfo(f).LastWriteTime; } catch { return DateTime.MinValue; } })
                .Select(f => {
                    string extLabel = Path.GetExtension(f).ToUpper();
                    if (string.IsNullOrEmpty(extLabel)) extLabel = "FILE";
                    
                    return $@"
                    <div class='card'>
                        <a class='title' href='/view?path={HttpUtility.UrlEncode(f)}' target='_blank'>{Path.GetFileName(f)}</a>
                        <div class='badge-container'>
                            <span class='badge type'>{extLabel}</span>
                            <span class='badge dir'>📁 {Path.GetDirectoryName(f)}</span>
                        </div>
                        <div class='preview' id='{f.GetHashCode()}'>{ExtractContent(f, true)}</div>
                        <div class='expand-btn' onclick=""toggle('{f.GetHashCode()}')"">EXPAND DOCUMENT ↓</div>
                    </div>";
                }).ToList();

            string localIp = GetLocalIPAddress();
            string folderListHtml = string.Join("", dirs.Select(d => $"<li>📁 {d}</li>"));

            return $@"<!DOCTYPE html><html><head><title>Siftlog Cathedral</title><style>{GetCSS()}</style>
            <script>function toggle(id){{ let e=document.getElementById(id); e.classList.toggle('open'); event.target.innerText=e.classList.contains('open')?'COLLAPSE ↑':'EXPAND DOCUMENT ↓'; }}</script></head>
            <body>
                <div class='nav'>
                    <h1>Siftlog Cathedral</h1>
                    <div class='network-panel'>
                        <div><b>LOCAL:</b> http://localhost:5000</div>
                        <div><b>NETWORK:</b> http://{localIp}:5000</div>
                        <div><b>GATEWAY:</b> <span class='gateway-url'>{TunnelUrl}</span></div>
                    </div>
                    <div class='status'>LAST SIFTED: {LastSiftedTime}</div>
                    
                    <div class='mapped-folders'>
                        <strong>Sediment Sources:</strong>
                        <ul>{folderListHtml}</ul>
                    </div>
                </div>
                <div class='main'>{string.Join("", cards)}</div>
            </body></html>";
        }

        // Generates the Single Document Reading View
        private static string GenerateViewerUI(string p, string b) => $@"<!DOCTYPE html><html><head><style>{GetCSS()}</style></head>
            <body class='viewer'>
                <div class='nav'><a href='/' class='btn'>← BACK TO CATHEDRAL</a><h1>{Path.GetFileName(p)}</h1></div>
                <div class='main'><div class='card full'>{b}</div></div>
            </body></html>";

        // THE STYLESHEET
        private static string GetCSS() => @"
            :root { --bg: #f8fafc; --text: #0f172a; --accent: #2563eb; --card: #ffffff; --border: #e2e8f0; --tag-bg: #f1f5f9; --tag-text: #475569;}
            body { background: var(--bg); color: var(--text); font-family: 'Segoe UI', system-ui, sans-serif; margin: 0; line-height: 1.6; }
            
            /* Header Styling */
            /* MODIFICATION: Removed 'position: sticky; top: 0;' to allow the header to scroll naturally */
            .nav { background: #fff; padding: 25px 10%; border-bottom: 4px solid var(--accent); z-index: 1000; box-shadow: 0 4px 15px rgba(0,0,0,0.05); }
            .nav h1 { margin: 0 0 10px 0; font-size: 32px; font-weight: 900; letter-spacing: -1px;}
            
            /* Network Panel */
            .network-panel { display: flex; gap: 20px; font-family: 'Consolas', monospace; font-size: 13px; color: #334155; margin-bottom: 10px; background: var(--tag-bg); padding: 10px; border-radius: 8px; border: 1px solid var(--border); }
            .gateway-url { color: var(--accent); font-weight: bold; }
            .status { font-size: 12px; font-weight: 800; color: #64748b; text-transform: uppercase; margin-bottom: 15px;}
            
            /* Mapped Folders Display */
            .mapped-folders { font-size: 13px; color: #475569; border-top: 1px dashed var(--border); padding-top: 10px; }
            .mapped-folders strong { color: var(--text); }
            .mapped-folders ul { list-style: none; padding: 0; margin: 5px 0 0 0; display: flex; flex-wrap: wrap; gap: 10px; }
            .mapped-folders li { background: #e2e8f0; padding: 4px 10px; border-radius: 6px; font-family: monospace; font-size: 12px;}

            .main { max-width: 950px; margin: 40px auto; padding: 0 20px; }
            .card { background: var(--card); border: 1px solid var(--border); border-radius: 16px; padding: 45px; margin-bottom: 35px; box-shadow: 0 4px 10px rgba(0,0,0,0.03); }
            .title { font-size: 28px; color: var(--accent); text-decoration: none; font-weight: 800; display: block; line-height: 1.2; }
            
            /* Upgraded Badge System for Paths */
            .badge-container { display: flex; gap: 10px; margin: 15px 0 25px 0; align-items: center; }
            .badge { font-family: 'Consolas', monospace; font-size: 13px; padding: 6px 12px; border-radius: 6px; font-weight: bold; }
            .badge.type { background: var(--accent); color: white; }
            .badge.dir { background: var(--tag-bg); color: var(--tag-text); border: 1px solid var(--border); }

            /* Preserves layout of Markdown and txt files */
            .preview, .full { white-space: pre-wrap; word-wrap: break-word; font-family: 'Consolas', 'Courier New', monospace; font-size: 15px; color: #334155; }
            .preview { max-height: 400px; overflow: hidden; position: relative; mask-image: linear-gradient(to bottom, black 70%, transparent 100%); }
            .preview.open { max-height: none; mask-image: none; }
            
            .expand-btn { margin-top: 25px; color: var(--accent); font-weight: 800; cursor: pointer; font-size: 14px; text-transform: uppercase; border-top: 1px dashed var(--border); padding-top: 15px;}
            .btn { text-decoration: none; color: var(--accent); border: 2px solid var(--accent); padding: 8px 16px; border-radius: 8px; float: right; font-weight: 800; font-size: 13px; transition: all 0.2s; }
            .btn:hover { background: var(--accent); color: white; }
        ";
    }
}