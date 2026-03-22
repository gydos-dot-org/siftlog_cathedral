# Siftlog 
**A Unified Digital Footprint Generator**

*Co-Authored by [Your Name] and Gemini*

Siftlog is a local application designed to aggregate your scattered digital thoughts—spanning text files, markdown, and eventual word-processing documents—into a single, elegant, reverse-chronological HTML blog. It serves this blog locally, allowing you to review your work from any device on your network without relying on external cloud hosting.

## Frequently Asked Questions (FAQ)

**Q: How do I select my files?**
A: You don't need to configure any text files or pathways. Upon launch, Siftlog will prompt you with a native Windows folder selection dialog. Simply point it to your root document folder.

**Q: How do I view the blog from my phone?**
A: Siftlog runs a lightweight web server on port `5000`. Ensure your phone is on the same Wi-Fi network as your PC. Open your phone's browser and type in your PC's local IP address followed by the port (e.g., `http://192.168.1.15:5000`).

**Q: Why are my `.docx` and Google Docs files not showing up yet?**
A: Parsing proprietary binary formats like `.doc` and interfacing with Google's API requires specific external libraries. The core engine is built to support `.txt`, `.md`, and `.vim` right out of the box. 

*Developer Note:* To enable Google Docs, drop your GCP JSON credentials into the project root, install `Google.Apis.Docs.v1` via NuGet, and inject the OAuth2 flow into the file scanning loop. For `.docx`, install the `DocumentFormat.OpenXml` package.

**Q: How does the syncing work?**
A: Every time you run Siftlog, it dynamically reads the directory, checks the `Last Modified` timestamps, and rebuilds the HTML state in memory. If a file is deleted from your drive, it will naturally drop from the blog on the next run.