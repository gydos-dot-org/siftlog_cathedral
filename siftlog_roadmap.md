# Siftlog: The Unified Digital Footprint
**Welcome to the new Siftlog engine.** This document is a test of the Markdig rendering pipeline, ensuring that rich text formatting survives the journey from the local drive to the browser.

## Current Milestones Achieved
We have successfully transitioned from a single-folder scanner to a robust, multi-directory aggregator. 

* **Multi-Folder Support:** Seamlessly pulls from disparate locations.
* **Auto-Launch:** Hooks into the Windows shell to boot the default browser.
* **Local Network Broadcasting:** Serves the blog to local IP addresses for mobile testing.
* **Rich Text Rendering:** Converts raw Markdown into polished HTML.

> "A tool is only as good as the friction it removes." 

## The Road Ahead: Cloud Integration
The next major leap is integrating external APIs, specifically **Google Docs**. 

Tackling the Google Docs API is going to be an exciting next step. Wrangling those JSON credentials and securely automating the authorization flow directly into our local C# environment will be a fun puzzle to solve. 

### Planned Features

| Feature | Complexity | Status |
| :--- | :--- | :--- |
| Markdig Integration | Low | Completed |
| Mobile IP Display | Low | Completed |
| Google Docs OAuth | High | Up Next |
| Global Search Bar | Medium | Planned |

### Code Snippet Test
Here is a look at the auto-launch logic we implemented earlier, rendered as a proper code block:

```csharp
private static void OpenBrowser(string url)
{
    Process.Start(new ProcessStartInfo 
    { 
        FileName = url, 
        UseShellExecute = true 
    });
}