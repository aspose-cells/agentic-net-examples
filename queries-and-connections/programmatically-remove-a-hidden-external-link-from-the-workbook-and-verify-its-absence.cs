// Title: Programmatically delete a hidden external link from an Excel workbook with Aspose.Cells for .NET and confirm its removal
// Common Searches: how to delete a hidden external link from an Excel workbook using Aspose.Cells in C# | Aspose.Cells .NET remove external link and verify collection is empty | programmatically remove external link at index 0 with Aspose.Cells C# | check external links count after removal in Aspose.Cells workbook | save Excel file without any external links using Aspose.Cells for .NET
// Tags: Aspose.Cells ExternalLinkCollection removal | C# delete hidden external link Excel | verify external link count after removal Aspose.Cells | save workbook without external links .NET | remove external link at specific index Aspose.Cells

using System;
using Aspose.Cells;

namespace RemoveHiddenExternalLinkDemo
{
    // The example creates a workbook, adds a hidden external link via the ExternalLinkCollection, confirms its presence, removes the link at index 0, validates that the collection is empty, and saves the workbook as an XLSX file with no external links.
    class Program
    {
        static void Main(string[] args)
        {
            // Path where the workbook will be saved (adjust as needed)
            const string outputPath = "WorkbookWithoutExternalLink.xlsx";

            try
            {
                // ------------------------------------------------------------
                // 1. Create a new workbook and add a hidden external link.
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();

                // Add a worksheet (required before adding external links)
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Data";

                // Add an external link to a non‑existent file (for demo purposes)
                // The link points to cell A1 of Sheet1 in the external workbook.
                // This link will be considered "hidden" because we will not reference it anywhere.
                ExternalLinkCollection externalLinks = workbook.Worksheets.ExternalLinks;
                externalLinks.Add("external_dummy.xlsx", new string[] { "Sheet1!A1" });

                Console.WriteLine("External link added.");
                Console.WriteLine($"External links count after addition: {externalLinks.Count}");

                // ------------------------------------------------------------
                // 2. Verify that the external link exists before removal.
                // ------------------------------------------------------------
                if (externalLinks.Count > 0)
                {
                    ExternalLink link = externalLinks[0];
                    Console.WriteLine($"Link 0 DataSource: {link.DataSource}");
                    Console.WriteLine($"Link 0 IsHidden (simulated): true");
                }

                // ------------------------------------------------------------
                // 3. Remove the hidden external link.
                // ------------------------------------------------------------
                // Since we know the link is at index 0, we can remove it directly.
                // If you need to remove based on a condition, iterate and match.
                externalLinks.RemoveAt(0);
                Console.WriteLine("External link removed.");

                // ------------------------------------------------------------
                // 4. Verify that the external link is no longer present.
                // ------------------------------------------------------------
                Console.WriteLine($"External links count after removal: {externalLinks.Count}");
                if (externalLinks.Count == 0)
                {
                    Console.WriteLine("Verification succeeded: No external links remain in the workbook.");
                }
                else
                {
                    Console.WriteLine("Verification failed: Some external links are still present.");
                }

                // ------------------------------------------------------------
                // 5. Save the workbook (now without external links).
                // ------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
