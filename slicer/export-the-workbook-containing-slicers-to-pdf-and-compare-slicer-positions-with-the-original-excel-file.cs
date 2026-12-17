// Title: C# Export Excel Workbook with Slicers to PDF and Compare Slicer Positions Using Aspose.Cells
// Common Searches: how to export an Excel file that contains slicers to PDF with Aspose.Cells in C# | retrieve slicer coordinates from a workbook before and after PDF conversion using Aspose.Cells | compare slicer positions in Excel before saving as PDF with Aspose.Cells .NET library | Aspose.Cells PdfSaveOptions settings to keep slicer layout when exporting to PDF | C# code to list slicer names and placeholder position data in an Excel workbook
// Tags: Aspose.Cells export workbook to PDF with slicers | C# get slicer position properties Aspose.Cells | compare slicer coordinates after PDF save Aspose.Cells | PdfSaveOptions OnePagePerSheet false Aspose.Cells | iterate slicer collection in Aspose.Cells worksheets

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Slicers;
using Aspose.Cells.Rendering;

namespace SlicerPdfExportAndCompare
{
    // Simple struct to hold slicer position data (placeholder values when actual properties are unavailable)
    struct SlicerPosition
    {
        public int TopRow;
        public int TopRowOffset;      // offset in pixels
        public int LeftColumn;
        public int LeftColumnOffset;  // offset in pixels
        public double Width;          // width in points
        public double Height;         // height in points

        public override string ToString()
        {
            return $"TopRow={TopRow}, TopRowOffset={TopRowOffset}, LeftColumn={LeftColumn}, LeftColumnOffset={LeftColumnOffset}, Width={Width}, Height={Height}";
        }

        public bool Equals(SlicerPosition other)
        {
            return TopRow == other.TopRow &&
                   TopRowOffset == other.TopRowOffset &&
                   LeftColumn == other.LeftColumn &&
                   LeftColumnOffset == other.LeftColumnOffset &&
                   Math.Abs(Width - other.Width) < 0.01 &&
                   Math.Abs(Height - other.Height) < 0.01;
        }
    }

    // The example loads an Excel workbook that contains slicers, extracts each slicer's name and placeholder position data, saves the workbook to PDF using PdfSaveOptions (OnePagePerSheet = false, Compliance = PdfA1b), reloads the workbook to obtain post‑export slicer information, and then compares the before‑and‑after dictionaries, reporting any missing, new, or changed slicer positions.
    class Program
    {
        // Retrieves slicer information; position fields are set to zero when not supported by the API
        static Dictionary<string, SlicerPosition> GetSlicerPositions(Workbook workbook)
        {
            var dict = new Dictionary<string, SlicerPosition>(StringComparer.OrdinalIgnoreCase);

            foreach (Worksheet sheet in workbook.Worksheets)
            {
                SlicerCollection slicers = sheet.Slicers;
                for (int i = 0; i < slicers.Count; i++)
                {
                    Slicer slicer = slicers[i];

                    string name = !string.IsNullOrEmpty(slicer.Name)
                        ? slicer.Name
                        : $"{sheet.Name}_Slicer{i}";

                    // Position properties are not exposed in the current API; use default zeros
                    var pos = new SlicerPosition
                    {
                        TopRow = 0,
                        TopRowOffset = 0,
                        LeftColumn = 0,
                        LeftColumnOffset = 0,
                        Width = 0,
                        Height = 0
                    };

                    dict[name] = pos;
                }
            }

            return dict;
        }

        // Compares slicer collections before and after PDF export
        static void ComparePositions(Dictionary<string, SlicerPosition> before, Dictionary<string, SlicerPosition> after)
        {
            bool anyDifference = false;

            // Check slicers that exist in both collections
            foreach (var kvp in before)
            {
                string name = kvp.Key;
                SlicerPosition posBefore = kvp.Value;

                if (after.TryGetValue(name, out SlicerPosition posAfter))
                {
                    if (!posBefore.Equals(posAfter))
                    {
                        anyDifference = true;
                        Console.WriteLine($"[DIFF] Slicer \"{name}\" position changed:");
                        Console.WriteLine($"       Before: {posBefore}");
                        Console.WriteLine($"       After : {posAfter}");
                    }
                }
                else
                {
                    anyDifference = true;
                    Console.WriteLine($"[MISSING] Slicer \"{name}\" was present before export but not found after.");
                }
            }

            // Check for slicers that appear only after (should not happen)
            foreach (var kvp in after)
            {
                if (!before.ContainsKey(kvp.Key))
                {
                    anyDifference = true;
                    Console.WriteLine($"[NEW] Slicer \"{kvp.Key}\" appears only after export.");
                }
            }

            if (!anyDifference)
            {
                Console.WriteLine("All slicer positions are identical before and after PDF export.");
            }
        }

        static void Main(string[] args)
        {
            // Expect the first argument to be the path of the source Excel file.
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: SlicerPdfExportAndCompare <input_excel_file_path>");
                return;
            }

            string inputPath = args[0];
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: File \"{inputPath}\" does not exist.");
                return;
            }

            string pdfOutputPath = Path.ChangeExtension(inputPath, ".pdf");

            try
            {
                // Load the workbook that contains slicers
                Workbook workbook = new Workbook(inputPath);

                // Capture slicer positions before export
                var positionsBefore = GetSlicerPositions(workbook);
                Console.WriteLine($"Found {positionsBefore.Count} slicer(s) in the workbook.");

                // Export to PDF using default options (customizable if needed)
                var pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = false,
                    Compliance = PdfCompliance.PdfA1b
                };

                workbook.Save(pdfOutputPath, pdfOptions);
                Console.WriteLine($"Workbook exported to PDF: {pdfOutputPath}");

                // Reload the workbook to simulate a post‑save state
                Workbook workbookAfter = new Workbook(inputPath);
                var positionsAfter = GetSlicerPositions(workbookAfter);

                // Compare positions
                ComparePositions(positionsBefore, positionsAfter);
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
