// Title: Applying a Gray6 dotted fill pattern to placeholder cells in an Excel workbook with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set Gray6 pattern for cells that contain specific text | replace placeholder text with dotted background using Aspose.Cells .NET | apply custom dot fill style to cells in an existing XLSX file with Aspose.Cells | iterate through used range and change cell style based on string value Aspose.Cells | save workbook after applying background pattern to placeholder cells in C#
// Tags: gray6 fill pattern Aspose.Cells | style cells based on string value C# | custom dot background Excel Aspose.Cells | modify cell style in existing XLSX Aspose.Cells | set cell pattern background color Aspose.Cells

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;

namespace ApplyCustomFillPattern
{
    // The example loads a template XLSX workbook, scans each worksheet's used range, identifies cells whose text equals "PLACEHOLDER" (case‑insensitive), and applies a Gray6 dotted fill pattern with black foreground and white background using the Aspose.Cells style API, then saves the updated workbook as a new file.
    class Program
    {
        static void Main(string[] args)
        {
            const string inputPath = "Template.xlsx";
            const string outputPath = "Template_WithDots.xlsx";

            try
            {
                // Verify that the input file exists to avoid FileNotFoundException.
                if (!File.Exists(inputPath))
                {
                    Console.Error.WriteLine($"Input file \"{inputPath}\" not found.");
                    return;
                }

                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);

                // Iterate through all worksheets.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Cells cells = sheet.Cells;

                    // Scan only the used range for efficiency.
                    int maxRow = cells.MaxDataRow;
                    int maxColumn = cells.MaxDataColumn;

                    for (int row = 0; row <= maxRow; row++)
                    {
                        for (int col = 0; col <= maxColumn; col++)
                        {
                            Cell cell = cells[row, col];

                            // Replace placeholder text with a dotted fill pattern.
                            if (cell.Type == CellValueType.IsString &&
                                string.Equals(cell.StringValue, "PLACEHOLDER", StringComparison.OrdinalIgnoreCase))
                            {
                                Style style = cell.GetStyle();

                                // Use a fine‑gray pattern (Gray6) to simulate small dots.
                                style.Pattern = BackgroundType.Gray6;
                                style.ForegroundColor = Color.Black;   // Dot colour
                                style.BackgroundColor = Color.White;   // Cell background colour

                                cell.SetStyle(style);
                            }
                        }
                    }
                }

                // Ensure the output directory exists.
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the modified workbook.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Successfully applied dot pattern. Output saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while applying the custom fill pattern:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
