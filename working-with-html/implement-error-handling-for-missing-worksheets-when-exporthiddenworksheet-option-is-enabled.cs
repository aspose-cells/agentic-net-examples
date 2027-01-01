// Title: Validate and handle missing hidden worksheets when ExportHiddenWorksheet is enabled during HTML export with Aspose.Cells for .NET (C#)
// Common Searches: how to catch missing hidden worksheet error when using ExportHiddenWorksheet in Aspose.Cells C# | Aspose.Cells HTML export fails if hidden sheet is removed with ExportHiddenWorksheet enabled | C# code sample for validating hidden worksheets before saving workbook as HTML using Aspose.Cells | handle InvalidOperationException for hidden worksheet export in Aspose.Cells .NET | export hidden worksheets to HTML with Aspose.Cells and ensure they exist
// Tags: Aspose.Cells ExportHiddenWorksheet validation | C# HTML export hidden worksheets error handling | Aspose.Cells missing hidden sheet detection | ExportOptions ExportHiddenWorksheet usage | Workbook.Save HTML hidden sheet check | Validate hidden worksheets before export Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace ExportHiddenWorksheetDemo
{
    // The example creates a workbook with visible and hidden sheets, then removes the hidden sheet to simulate a missing worksheet scenario. ExportOptions are set with ExportHiddenWorksheet = true. Before calling Workbook.Save as HTML, the method ValidateHiddenWorksheetsExist checks for the presence of hidden sheets and throws an InvalidOperationException if none are found. The exception is caught and a clear error message is displayed, while other exceptions are reported as unexpected errors.
    class Program
    {
        static void Main(string[] args)
        {
            const string outputHtmlPath = "ExportedWorkbook.html";

            // Create a new workbook and add sample data
            Workbook workbook = new Workbook();

            // Worksheet 0 – visible
            Worksheet visibleSheet = workbook.Worksheets[0];
            visibleSheet.Name = "VisibleSheet";
            visibleSheet.Cells["A1"].PutValue("This is a visible sheet.");

            // Worksheet 1 – hidden
            Worksheet hiddenSheet = workbook.Worksheets.Add("HiddenSheet");
            hiddenSheet.Cells["A1"].PutValue("This is a hidden sheet.");
            hiddenSheet.IsVisible = false; // Mark as hidden

            // Simulate a missing worksheet scenario by removing the hidden sheet
            workbook.Worksheets.RemoveAt(hiddenSheet.Index);

            // Export options (replaces GridHtmlSaveOptions)
            ExportOptions exportOptions = new ExportOptions
            {
                ExportHiddenWorksheet = true,
                ExportActiveWorksheetOnly = false
            };

            try
            {
                // Validate hidden worksheets existence when the option is enabled
                ValidateHiddenWorksheetsExist(workbook, exportOptions);

                // Preserve original visibility states
                bool[] originalVisibility = new bool[workbook.Worksheets.Count];
                for (int i = 0; i < workbook.Worksheets.Count; i++)
                {
                    originalVisibility[i] = workbook.Worksheets[i].IsVisible;
                }

                // If ExportHiddenWorksheet is true, make hidden sheets visible for export
                if (exportOptions.ExportHiddenWorksheet)
                {
                    foreach (Worksheet ws in workbook.Worksheets)
                    {
                        ws.IsVisible = true;
                    }
                }

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputHtmlPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Perform the actual HTML export
                workbook.Save(outputHtmlPath, SaveFormat.Html);

                // Restore original visibility states
                for (int i = 0; i < workbook.Worksheets.Count; i++)
                {
                    workbook.Worksheets[i].IsVisible = originalVisibility[i];
                }

                Console.WriteLine($"Workbook exported successfully to '{outputHtmlPath}'.");
            }
            catch (Exception ex)
            {
                // Handle missing worksheet errors
                if (ex.Message.Contains("hidden worksheet", StringComparison.OrdinalIgnoreCase))
                {
                    Console.WriteLine("Error: One or more worksheets referenced for export are missing.");
                }
                else
                {
                    Console.WriteLine($"Unexpected error during export: {ex.Message}");
                }
            }
        }

        private static void ValidateHiddenWorksheetsExist(Workbook workbook, ExportOptions options)
        {
            if (!options.ExportHiddenWorksheet)
                return;

            int hiddenCount = 0;
            foreach (Worksheet ws in workbook.Worksheets)
            {
                if (!ws.IsVisible)
                    hiddenCount++;
            }

            if (hiddenCount == 0)
            {
                // Throw an exception indicating the problem
                throw new InvalidOperationException(
                    "ExportHiddenWorksheet is enabled, but there are no hidden worksheets to export. " +
                    "A hidden worksheet may have been removed unexpectedly.");
            }
        }

        // Simple options class to replace GridHtmlSaveOptions
        private class ExportOptions
        {
            public bool ExportHiddenWorksheet { get; set; } = true;
            public bool ExportActiveWorksheetOnly { get; set; } = false;
        }
    }
}
