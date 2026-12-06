// Title: Generate a Japanese‑formatted date report with original Gregorian values using Aspose.Cells for .NET (C#)
// Common Searches: asp.net aspose.cells generate worksheet listing cells with DateTime values formatted in Japanese culture | c# how to create a report of Excel dates showing both Gregorian and Japanese formatted strings using Aspose.Cells | aspose.cells enumerate date cells and output ja-jp formatted dates in a new sheet | c# convert Gregorian dates to Japanese era format in Excel with Aspose.Cells and save report
// Tags: Aspose.Cells Japanese date report | Aspose.Cells iterate DateTime cells | Aspose.Cells format date with ja-JP culture | Aspose.Cells add report worksheet | Aspose.Cells column auto-fit | Aspose.Cells preserve original Gregorian date

using System;
using System.Globalization;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsJapaneseDateReport
{
    // The C# program loads an input workbook, adds a worksheet named "JapaneseDateReport", scans every worksheet for cells containing DateTime values, records each cell's address, the original Gregorian date (yyyy-MM-dd), and the same date formatted with the ja-JP culture (yyyy年M月d日). It then auto‑fits the columns and saves the workbook to the specified output path.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: AsposeCellsJapaneseDateReport <inputWorkbookPath> <outputWorkbookPath>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            // Ensure the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Add a new worksheet for the report
                int reportIndex = workbook.Worksheets.Add();
                Worksheet reportSheet = workbook.Worksheets[reportIndex];
                reportSheet.Name = "JapaneseDateReport";

                // Write header row
                reportSheet.Cells[0, 0].PutValue("Cell Address");
                reportSheet.Cells[0, 1].PutValue("Original Gregorian");
                reportSheet.Cells[0, 2].PutValue("Japanese Date");

                int reportRow = 1; // start after header

                // CultureInfo for Japanese formatting
                CultureInfo japaneseCulture = new CultureInfo("ja-JP");

                // Iterate through all worksheets except the report sheet
                for (int wsIdx = 0; wsIdx < workbook.Worksheets.Count; wsIdx++)
                {
                    if (wsIdx == reportIndex) continue; // skip report sheet

                    Worksheet ws = workbook.Worksheets[wsIdx];
                    Cells cells = ws.Cells;

                    // Determine the used range
                    int maxRow = cells.MaxDataRow;
                    int maxCol = cells.MaxDataColumn;

                    for (int row = 0; row <= maxRow; row++)
                    {
                        for (int col = 0; col <= maxCol; col++)
                        {
                            Cell cell = cells[row, col];

                            // Check if the cell contains a date/time value
                            if (cell.Type == CellValueType.IsDateTime)
                            {
                                // Get the original Gregorian DateTime
                                DateTime originalDate = cell.DateTimeValue;

                                // Format the date using Japanese culture (e.g., 2023年10月15日)
                                string japaneseDate = originalDate.ToString("yyyy\"年\"M\"月\"d\"日\"", japaneseCulture);

                                // Record the information in the report sheet
                                reportSheet.Cells[reportRow, 0].PutValue(cell.Name); // e.g., A1
                                reportSheet.Cells[reportRow, 1].PutValue(originalDate.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture));
                                reportSheet.Cells[reportRow, 2].PutValue(japaneseDate);

                                reportRow++;
                            }
                        }
                    }
                }

                // Auto-fit columns for better readability
                reportSheet.AutoFitColumns();

                // Save the workbook with the report
                workbook.Save(outputPath);
                Console.WriteLine($"Report generated successfully and saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
