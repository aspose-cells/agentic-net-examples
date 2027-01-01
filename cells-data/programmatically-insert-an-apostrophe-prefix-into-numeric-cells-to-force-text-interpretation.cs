// Title: Add an apostrophe prefix to numeric cells in an Excel workbook using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# add leading apostrophe to numeric cells to store as text | C# set QuotePrefix on numeric values in an Excel worksheet with Aspose.Cells | How to convert numeric cells to text with an apostrophe using Aspose.Cells .NET API | Iterate over used range and apply QuotePrefix style to numbers in Aspose.Cells | Force Excel numbers to be treated as strings in Aspose.Cells C# example
// Tags: apply QuotePrefix style to numeric cells Aspose.Cells | prepend apostrophe to Excel numbers programmatically C# | convert numeric cell to text Aspose.Cells .NET | iterate used range modify cell style Aspose.Cells | force numeric values to be stored as text Excel Aspose

using System;
using System.IO;
using Aspose.Cells;

namespace QuotePrefixDemo
{
    // The sample loads an existing workbook or creates one with sample data, scans the used range, and for each numeric cell creates a style with QuotePrefix enabled, applies it via a StyleFlag, optionally prepends an explicit apostrophe to the cell's displayed text, counts the modified cells, and saves the updated workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output workbooks
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            Workbook workbook = null;

            try
            {
                // Load an existing workbook if it exists; otherwise create a new one with sample data
                if (File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a new workbook with sample numeric data.");
                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];
                    Cells cells = ws.Cells;

                    // Populate some numeric and non‑numeric values for demonstration
                    cells["A1"].PutValue(12345);          // numeric
                    cells["A2"].PutValue(67.89);          // numeric
                    cells["A3"].PutValue("Text");         // string
                    cells["B1"].PutValue(0);              // numeric zero
                    cells["B2"].PutValue(DateTime.Now);   // date/time (not numeric)
                    cells["B3"].PutValue(true);           // boolean
                }

                Worksheet worksheet = workbook.Worksheets[0];
                Cells sheetCells = worksheet.Cells;

                // Determine the used range of the worksheet
                int maxRow = sheetCells.MaxDataRow;
                int maxCol = sheetCells.MaxDataColumn;

                int processedCount = 0;

                // Iterate through each cell in the used range
                for (int row = 0; row <= maxRow; row++)
                {
                    for (int col = 0; col <= maxCol; col++)
                    {
                        Cell cell = sheetCells[row, col];

                        // Check if the cell contains a numeric value
                        if (cell.Type == CellValueType.IsNumeric)
                        {
                            // Create a new style with QuotePrefix enabled
                            Style quoteStyle = workbook.CreateStyle();
                            quoteStyle.QuotePrefix = true;

                            // Create a StyleFlag that indicates only QuotePrefix should be applied
                            StyleFlag flag = new StyleFlag();
                            flag.QuotePrefix = true;

                            // Apply the style to the cell
                            cell.SetStyle(quoteStyle, flag);

                            // Optionally, prepend an explicit apostrophe to the cell's displayed text.
                            // This is not strictly required when QuotePrefix is set, but demonstrates the effect.
                            string originalText = cell.StringValue; // numeric value converted to string
                            cell.PutValue($"'{originalText}");

                            processedCount++;
                        }
                    }
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Processing complete. {processedCount} numeric cell(s) were prefixed with an apostrophe.");
                Console.WriteLine($"Modified workbook saved as \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
