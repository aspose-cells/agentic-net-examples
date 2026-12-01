// Title: Check if the VLOOKUP function is supported by Aspose.Cells for .NET using C#
// Common Searches: C# program to verify VLOOKUP presence in Aspose.Cells supported functions list | How to programmatically determine if an Excel function is available in Aspose.Cells .NET | Retrieve Aspose.Cells supported functions page with HttpClient and search for VLOOKUP | Use regex in C# to detect VLOOKUP support in Aspose.Cells documentation | Implement fallback URL when checking Aspose.Cells documentation for a specific function
// Tags: aspocells vlookup support verification c# | httpclient download aspocells supported functions page | regex search aspocells documentation excel function | fallback url handling aspocells documentation retrieval | excel function availability check aspocells

using System;
using System.IO;
using System.Net.Http;
using System.Text.RegularExpressions;
using System.Threading.Tasks;

namespace AsposeCellsVlookupCheck
{
    // The example downloads the Aspose.Cells Supported Excel Functions page (trying a primary and a fallback URL) with HttpClient, then uses a case‑insensitive regular expression to locate the word VLOOKUP in the HTML. It reports whether VLOOKUP is listed and returns an appropriate exit code while handling network errors and timeouts.
    class Program
    {
        // Primary URL of the Aspose.Cells Supported Excel Functions documentation page
        private const string PrimarySupportedFunctionsUrl = "https://docs.aspose.com/cells/net/supported-excel-functions/";
        // Fallback URL in case the primary one changes
        private const string FallbackSupportedFunctionsUrl = "https://reference.aspose.com/cells/net/supported-excel-functions/";

        static async Task<int> Main(string[] args)
        {
            try
            {
                Console.WriteLine("Checking if VLOOKUP function is supported by Aspose.Cells...");

                using (HttpClient client = new HttpClient())
                {
                    client.Timeout = TimeSpan.FromSeconds(30);

                    string html = await DownloadDocumentationAsync(client, PrimarySupportedFunctionsUrl)
                                 ?? await DownloadDocumentationAsync(client, FallbackSupportedFunctionsUrl);

                    if (html == null)
                    {
                        Console.Error.WriteLine("Unable to retrieve the documentation page.");
                        return 2;
                    }

                    // Simple check: look for the exact function name in the HTML (case‑insensitive)
                    bool isSupported = Regex.IsMatch(html, @"\bVLOOKUP\b", RegexOptions.IgnoreCase);

                    Console.WriteLine(isSupported
                        ? "Result: VLOOKUP **is** listed in the Supported Excel Functions documentation."
                        : "Result: VLOOKUP **is NOT** listed in the Supported Excel Functions documentation.");

                    return isSupported ? 0 : 1;
                }
            }
            catch (HttpRequestException hre)
            {
                Console.Error.WriteLine($"Network error while accessing the documentation: {hre.Message}");
                return 2;
            }
            catch (TaskCanceledException tce)
            {
                Console.Error.WriteLine($"Request timed out: {tce.Message}");
                return 3;
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Unexpected error: {ex.Message}");
                return 4;
            }
        }

        // Attempts to download the documentation page; returns null if the request fails (e.g., 404)
        private static async Task<string?> DownloadDocumentationAsync(HttpClient client, string url)
        {
            try
            {
                HttpResponseMessage response = await client.GetAsync(url);
                if (!response.IsSuccessStatusCode)
                    return null;

                return await response.Content.ReadAsStringAsync();
            }
            catch
            {
                // Swallow exceptions here; they will be handled by the caller
                return null;
            }
        }
    }
}
