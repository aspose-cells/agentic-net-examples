using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsMergeExport
{
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file paths
            string inputPath = "input.xlsx";
            string outputPath = "output.html";

            try
            {
                // Ensure the input workbook exists; if not, create a simple workbook for demonstration
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a sample workbook.");

                    Workbook sampleWorkbook = new Workbook();
                    Worksheet sampleSheet = sampleWorkbook.Worksheets[0];
                    Cells cells = sampleSheet.Cells;

                    // Populate some sample data
                    cells["A1"].PutValue("Header 1");
                    cells["B1"].PutValue("Header 2");
                    cells["C1"].PutValue("Header 3");
                    cells["A2"].PutValue("Row 1, Col A");
                    cells["B2"].PutValue("Row 1, Col B");
                    cells["C2"].PutValue("Row 1, Col C");
                    cells["A3"].PutValue("Row 2, Col A");
                    cells["B3"].PutValue("Row 2, Col B");
                    cells["C3"].PutValue("Row 2, Col C");

                    // Save the sample workbook so the rest of the code can load it normally
                    sampleWorkbook.Save(inputPath);
                    Console.WriteLine($"Sample workbook saved to \"{inputPath}\".");
                }

                // Load the workbook from the input file
                Workbook workbook = new Workbook(inputPath);
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cellsToMerge = worksheet.Cells;

                // Merge cells across rows.
                // Example: merge range A1:C2 (rows 0-1, columns 0-2) into a single cell.
                // Parameters: firstRow, firstColumn, totalRows, totalColumns
                int firstRow = 0;      // Row index for A1
                int firstColumn = 0;   // Column index for A1
                int totalRows = 2;     // Merge two rows (A1:C2)
                int totalColumns = 3;  // Merge three columns (A, B, C)

                Console.WriteLine($"Merging cells from ({firstRow},{firstColumn}) spanning {totalRows} rows and {totalColumns} columns.");
                cellsToMerge.Merge(firstRow, firstColumn, totalRows, totalColumns);

                // Optional: set a style for the merged cell to demonstrate that merging worked
                Style mergedStyle = workbook.CreateStyle();
                mergedStyle.HorizontalAlignment = TextAlignmentType.Center;
                mergedStyle.VerticalAlignment = TextAlignmentType.Center;
                mergedStyle.Font.IsBold = true;
                mergedStyle.Font.Size = 12;
                mergedStyle.ForegroundColor = System.Drawing.Color.LightYellow;
                mergedStyle.Pattern = BackgroundType.Solid;
                cellsToMerge[firstRow, firstColumn].SetStyle(mergedStyle);
                cellsToMerge[firstRow, firstColumn].PutValue("Merged Header");

                // Prepare HTML save options
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    ExportGridLines = true,          // Export grid lines for better table visibility
                    ExportActiveWorksheetOnly = true // Export only the first worksheet
                };

                // Save the workbook as an HTML file with tables
                Console.WriteLine($"Saving merged workbook to HTML file \"{outputPath}\".");
                workbook.Save(outputPath, htmlOptions);

                Console.WriteLine("Export completed successfully.");
            }
            catch (Exception ex)
            {
                // Report any unexpected errors without suppressing them
                Console.Error.WriteLine("An error occurred during processing:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}