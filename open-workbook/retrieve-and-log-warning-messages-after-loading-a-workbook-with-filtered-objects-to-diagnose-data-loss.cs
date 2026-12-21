// Title: Capture and log Aspose.Cells warning messages with IWarningCallback while loading an XLSX workbook and exporting to HTML in C#
// Common Searches: how to capture Aspose.Cells warning messages when loading a workbook in C# | using IWarningCallback to retrieve duplicate name warnings in Aspose.Cells .NET | log warnings from Aspose.Cells during HTML export in C# | diagnose data loss by collecting warning info with Aspose.Cells LoadOptions | example of custom warning callback for Aspose.Cells workbook load
// Tags: IWarningCallback implementation Aspose.Cells C# | load workbook with warning callback Aspose.Cells | capture duplicate defined name warnings Aspose.Cells | HTML export warning collection Aspose.Cells | diagnostic warning logging Aspose.Cells .NET

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsWarningDemo
{
    // Custom implementation of IWarningCallback to collect warnings
    // The example creates an XLSX file containing duplicate defined names, implements a custom IWarningCallback to collect WarningInfo objects, loads the workbook with LoadOptions that reference the callback, prints all captured warnings, then triggers additional warnings by setting print title rows and saving the workbook to HTML using HtmlSaveOptions that reuse the same callback, finally outputting the accumulated warnings for diagnostic purposes.
    public class CollectingWarningCallback : IWarningCallback
    {
        // Store all warnings received
        public List<WarningInfo> Warnings { get; } = new List<WarningInfo>();

        // Called by Aspose.Cells whenever a warning occurs
        public void Warning(WarningInfo warningInfo)
        {
            Warnings.Add(warningInfo);
            Console.WriteLine($"[Warning] Type: {warningInfo.Type}, Description: {warningInfo.Description}");
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            const string tempWorkbookPath = "TempDuplicateNames.xlsx";

            try
            {
                // ------------------------------------------------------------
                // Step 1: Create a workbook that will generate a warning when loaded.
                // Duplicate defined names cause a warning of type DuplicateName.
                // ------------------------------------------------------------
                CreateWorkbookWithDuplicateNames(tempWorkbookPath);

                // ------------------------------------------------------------
                // Step 2: Prepare LoadOptions with a warning callback.
                // ------------------------------------------------------------
                var warningCallback = new CollectingWarningCallback();

                var loadOptions = new LoadOptions(LoadFormat.Xlsx)
                {
                    WarningCallback = warningCallback
                };

                // ------------------------------------------------------------
                // Step 3: Load the workbook using the configured LoadOptions.
                // ------------------------------------------------------------
                if (!File.Exists(tempWorkbookPath))
                {
                    Console.WriteLine($"Error: File '{tempWorkbookPath}' not found.");
                    return;
                }

                Console.WriteLine("\nLoading workbook with warning callback attached...");
                var workbook = new Workbook(tempWorkbookPath, loadOptions);

                // ------------------------------------------------------------
                // Step 4: Output all captured warnings after loading.
                // ------------------------------------------------------------
                Console.WriteLine("\n=== Captured Warnings After Loading ===");
                if (warningCallback.Warnings.Count == 0)
                {
                    Console.WriteLine("No warnings were generated during loading.");
                }
                else
                {
                    for (int i = 0; i < warningCallback.Warnings.Count; i++)
                    {
                        var info = warningCallback.Warnings[i];
                        Console.WriteLine($"{i + 1}. Type: {info.Type}");
                        Console.WriteLine($"   Description: {info.Description}");
                    }
                }

                // ------------------------------------------------------------
                // Optional: Demonstrate that further operations also raise warnings.
                // ------------------------------------------------------------
                var saveOptions = new HtmlSaveOptions
                {
                    WarningCallback = warningCallback // reuse same callback
                };

                // Introduce a feature that triggers a warning in HTML export (print title rows)
                workbook.Worksheets[0].PageSetup.PrintTitleRows = "$1:$1";

                Console.WriteLine("\nSaving workbook to HTML to generate additional warnings...");
                workbook.Save("OutputWithWarnings.html", saveOptions);

                Console.WriteLine("\n=== All Captured Warnings After Save ===");
                for (int i = 0; i < warningCallback.Warnings.Count; i++)
                {
                    var info = warningCallback.Warnings[i];
                    Console.WriteLine($"{i + 1}. Type: {info.Type}");
                    Console.WriteLine($"   Description: {info.Description}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        // Helper method to create a workbook that contains duplicate defined names.
        // This will cause a warning of type DuplicateName when the workbook is loaded.
        private static void CreateWorkbookWithDuplicateNames(string filePath)
        {
            try
            {
                var wb = new Workbook();
                var ws = wb.Worksheets[0];
                ws.Cells["A1"].PutValue(10);
                ws.Cells["A2"].PutValue(20);
                ws.Cells["A3"].PutValue(30);

                // Add a named range "MyRange"
                int idx1 = wb.Worksheets.Names.Add("MyRange");
                Name name1 = wb.Worksheets.Names[idx1];
                name1.RefersTo = "=Sheet1!$A$1:$A$3";

                // Add another named range with the same name to trigger a duplicate name warning
                int idx2 = wb.Worksheets.Names.Add("MyRange");
                Name name2 = wb.Worksheets.Names[idx2];
                name2.RefersTo = "=Sheet1!$A$2:$A$4";

                wb.Save(filePath, SaveFormat.Xlsx);
                Console.WriteLine($"Created workbook with duplicate defined names at '{filePath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to create workbook: {ex.Message}");
                throw;
            }
        }
    }
}
