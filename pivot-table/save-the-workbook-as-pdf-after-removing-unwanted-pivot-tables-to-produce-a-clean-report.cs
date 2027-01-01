// Title: C# code to delete unwanted pivot tables from an Excel workbook and save the result as a PDF with Aspose.Cells
// Common Searches: C# Aspose.Cells delete specific pivot tables before converting Excel to PDF | How to keep selected pivot tables while exporting a workbook to PDF using Aspose.Cells | Remove all pivot tables except a whitelist and generate PDF in .NET | Aspose.Cells programmatically filter pivot tables by name and save as PDF | Export cleaned Excel file to PDF with one page per sheet using Aspose.Cells C#
// Tags: remove pivot tables Aspose.Cells C# | filter pivot tables by name Aspose.Cells | export workbook to PDF Aspose.Cells | PdfSaveOptions OnePagePerSheet Aspose.Cells | clean Excel before PDF conversion C# | pivot table cleanup Aspose.Cells

using System;
using System.Collections.Generic;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Pivot;

namespace RemovePivotAndSavePdf
{
    // The example loads an Excel workbook, optionally retains pivot tables whose names are supplied via a command‑line list, removes all other pivot tables from each worksheet, and then saves the cleaned workbook as a PDF using Aspose.Cells with PdfSaveOptions (e.g., one page per sheet).
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: RemovePivotAndSavePdf <input.xlsx> <output.pdf> [keepPivotNames]");
                return;
            }

            string inputPath = args[0];
            string outputPdfPath = args[1];
            HashSet<string> keepNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            if (args.Length >= 3 && !string.IsNullOrWhiteSpace(args[2]))
            {
                foreach (var name in args[2].Split(new[] { ',' }, StringSplitOptions.RemoveEmptyEntries))
                {
                    keepNames.Add(name.Trim());
                }
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook: {inputPath}");

                // Iterate through each worksheet and remove unwanted pivot tables
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Collect indexes of pivot tables to delete (cannot modify collection while iterating)
                    List<int> indexesToRemove = new List<int>();

                    for (int i = 0; i < sheet.PivotTables.Count; i++)
                    {
                        PivotTable pt = sheet.PivotTables[i];
                        string ptName = pt.Name ?? string.Empty;

                        // If a keep list is provided and this pivot table is in it, skip removal
                        if (keepNames.Count > 0 && keepNames.Contains(ptName))
                        {
                            Console.WriteLine($"Keeping pivot table '{ptName}' in sheet '{sheet.Name}'.");
                            continue;
                        }

                        // Mark for removal
                        indexesToRemove.Add(i);
                        Console.WriteLine($"Marked pivot table '{ptName}' for removal from sheet '{sheet.Name}'.");
                    }

                    // Remove marked pivot tables in reverse order to keep indexes valid
                    for (int i = indexesToRemove.Count - 1; i >= 0; i--)
                    {
                        int idx = indexesToRemove[i];
                        sheet.PivotTables.RemoveAt(idx);
                        Console.WriteLine($"Removed pivot table at index {idx} from sheet '{sheet.Name}'.");
                    }
                }

                // Prepare PDF save options (optional customizations can be added here)
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Example: one page per worksheet
                    OnePagePerSheet = true,
                    // Example: set compliance if needed
                    // Compliance = PdfCompliance.PdfA1b
                };

                // Save the cleaned workbook as PDF
                workbook.Save(outputPdfPath, pdfOptions);
                Console.WriteLine($"Workbook saved as PDF: {outputPdfPath}");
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
