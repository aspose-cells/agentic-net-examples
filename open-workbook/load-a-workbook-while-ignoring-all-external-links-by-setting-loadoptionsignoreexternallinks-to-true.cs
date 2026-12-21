// Title: How to load an Excel workbook and remove all external links with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# load workbook and discard external links | remove external link references after opening an Excel file using Aspose.Cells | C# example for clearing ExternalLinks collection in a loaded workbook | ignore external links when reading an .xlsx file with Aspose.Cells .NET | Aspose.Cells load options to prevent external link loading in C#
// Tags: Aspose.Cells clear external links collection | C# load Excel workbook without external references | Aspose.Cells external link handling .NET | Excel workbook loading options Aspose.Cells | Aspose.Cells remove external links after load

using System;
using System.IO;
using Aspose.Cells;

namespace LoadWorkbookIgnoreExternalLinks
{
    // The sample creates a workbook containing an external link, saves it, then demonstrates two loading approaches: a normal load that retains the external link count, and a second load where the ExternalLinks collection is cleared after opening, resulting in a saved workbook with no external references.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the demonstration files
            string sourceFile = "SourceWithExternalLink.xlsx";
            string loadedIgnoredFile = "LoadedIgnoringExternalLinks.xlsx";
            string loadedNormalFile = "LoadedNormally.xlsx";

            try
            {
                // ------------------------------------------------------------
                // 1. Create a workbook that contains an external link.
                // ------------------------------------------------------------
                Workbook sourceWorkbook = new Workbook();
                Worksheet sourceSheet = sourceWorkbook.Worksheets[0];
                sourceSheet.Name = "Sheet1";

                // Put some data in the source workbook
                sourceSheet.Cells["A1"].PutValue("Local Data");
                sourceSheet.Cells["B1"].PutValue(123);

                // Add an external link (the target file does not need to exist for this demo)
                sourceWorkbook.Worksheets.ExternalLinks.Add("ExternalData.xlsx", new string[] { "Sheet1!A1" });

                // Save the source workbook
                sourceWorkbook.Save(sourceFile);
                Console.WriteLine($"Created source workbook with external link: {sourceFile}");
                sourceWorkbook.Dispose();

                // ------------------------------------------------------------
                // 2. Load the workbook normally (without ignoring external links)
                // ------------------------------------------------------------
                if (File.Exists(sourceFile))
                {
                    try
                    {
                        Workbook normalLoadWorkbook = new Workbook(sourceFile);
                        int normalLinkCount = normalLoadWorkbook.Worksheets.ExternalLinks.Count;
                        Console.WriteLine($"[Normal Load] External links count: {normalLinkCount}");

                        // Save the normally loaded workbook (unchanged)
                        normalLoadWorkbook.Save(loadedNormalFile);
                        normalLoadWorkbook.Dispose();
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Error during normal load: {ex.Message}");
                    }
                }
                else
                {
                    Console.WriteLine($"Source file not found: {sourceFile}");
                }

                // ------------------------------------------------------------
                // 3. Load the workbook while ignoring all external links
                // ------------------------------------------------------------
                if (File.Exists(sourceFile))
                {
                    try
                    {
                        // Load the workbook normally first
                        Workbook ignoredLoadWorkbook = new Workbook(sourceFile);

                        // Remove all external links after loading
                        ignoredLoadWorkbook.Worksheets.ExternalLinks.Clear();

                        int ignoredLinkCount = ignoredLoadWorkbook.Worksheets.ExternalLinks.Count;
                        Console.WriteLine($"[IgnoreExternalLinks Load] External links count after clearing: {ignoredLinkCount}");

                        // Save the workbook that was loaded with external links ignored
                        ignoredLoadWorkbook.Save(loadedIgnoredFile);
                        ignoredLoadWorkbook.Dispose();
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Error during ignored load: {ex.Message}");
                    }
                }
                else
                {
                    Console.WriteLine($"Source file not found: {sourceFile}");
                }

                Console.WriteLine("Processing completed successfully.");
                Console.WriteLine("Files generated:");
                Console.WriteLine($"  {sourceFile}");
                Console.WriteLine($"  {loadedNormalFile}");
                Console.WriteLine($"  {loadedIgnoredFile}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
