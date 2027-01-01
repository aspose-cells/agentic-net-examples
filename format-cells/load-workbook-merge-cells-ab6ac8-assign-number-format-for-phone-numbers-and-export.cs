// Title: Merge cells AB6:AC8 and set custom phone number format (###) ###‑#### with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# merge a rectangular range and format it as a phone number | Apply custom phone number format (###) ###-#### to merged cells using Aspose.Cells | C# code to merge cells AB6 to AC8 and assign phone number formatting with Aspose.Cells | How to create a style with (###) ###-#### format and apply it to a merged range in Aspose.Cells | Export workbook after merging cells and applying a custom number format with Aspose.Cells .NET
// Tags: merge cells range Aspose.Cells C# | custom phone number format Aspose.Cells | apply style to merged cells Aspose.Cells | save workbook as xlsx Aspose.Cells | create custom number format Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsMergeAndFormat
{
    // The example loads an existing workbook (or creates a new one), merges the range AB6:AC8 on the first worksheet, defines a style with the custom phone number format "(###) ###-####", applies the style to the merged cells, and saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths.
            // If arguments are supplied, use them; otherwise fall back to default names.
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "output.xlsx";

            try
            {
                // Load the workbook. If the file does not exist, create a new workbook.
                Workbook workbook;
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    workbook = new Workbook();
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Created a new workbook.");
                }

                // Access the first worksheet (index 0).
                Worksheet worksheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // 1. Merge cells AB6:AC8
                // ------------------------------------------------------------
                // Column indices are zero‑based: A=0, B=1, …, Z=25, AA=26, AB=27, AC=28
                // Row indices are zero‑based: row 6 => index 5
                int startRow = 5;      // Row 6
                int startColumn = 27;  // Column AB
                int totalRows = 3;     // Rows 6,7,8
                int totalColumns = 2;  // Columns AB,AC

                worksheet.Cells.Merge(startRow, startColumn, totalRows, totalColumns);
                Console.WriteLine("Merged cells AB6:AC8.");

                // ------------------------------------------------------------
                // 2. Assign phone number format "(###) ###‑####"
                // ------------------------------------------------------------
                // Create a style and set the custom number format.
                Style phoneStyle = workbook.CreateStyle();
                phoneStyle.Custom = "(###) ###-####";

                // Apply the style to the top‑left cell of the merged range (AB6).
                // The style automatically propagates to the whole merged area.
                worksheet.Cells[startRow, startColumn].SetStyle(phoneStyle);
                Console.WriteLine("Applied phone number format \"(###) ###-####\" to the merged cells.");

                // ------------------------------------------------------------
                // 3. Save the workbook (export)
                // ------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Report any unexpected errors without swallowing them.
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
                Environment.Exit(1);
            }
        }
    }
}
