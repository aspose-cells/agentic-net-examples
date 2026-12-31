using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsFindDates
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust as needed. The input file must exist and contain a named range.
            string inputFile = "input.xlsx";
            string outputFile = "output.xlsx";
            string namedRange = "DateRange"; // the name of the range to search within

            try
            {
                // Ensure the input file exists; if not, create a simple workbook with a named range for demo purposes.
                if (!File.Exists(inputFile))
                {
                    CreateDemoWorkbook(inputFile, namedRange);
                    Console.WriteLine($"Demo workbook created at \"{inputFile}\" with named range \"{namedRange}\".");
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputFile);

                // Retrieve the named range (fully qualify to avoid ambiguity with System.Range)
                Aspose.Cells.Range range = workbook.Worksheets.GetRangeByName(namedRange);
                if (range == null)
                {
                    Console.WriteLine($"Named range \"{namedRange}\" was not found in the workbook.");
                    return;
                }

                int matchCount = 0;
                DateTime cutoffDate = DateTime.Now.AddYears(-1);

                // Iterate through the cells in the named range
                for (int row = range.FirstRow; row <= range.FirstRow + range.RowCount - 1; row++)
                {
                    for (int col = range.FirstColumn; col <= range.FirstColumn + range.ColumnCount - 1; col++)
                    {
                        Cell cell = range.Worksheet.Cells[row, col];
                        if (cell.Type == CellValueType.IsDateTime && cell.DateTimeValue < cutoffDate)
                        {
                            // Highlight the cell (yellow background)
                            Style style = cell.GetStyle();
                            style.ForegroundColor = Color.Yellow;
                            style.Pattern = BackgroundType.Solid;
                            cell.SetStyle(style);

                            matchCount++;
                        }
                    }
                }

                // Save the modified workbook
                workbook.Save(outputFile);
                Console.WriteLine($"Search completed. {matchCount} cell(s) with dates older than one year were found and highlighted.");
                Console.WriteLine($"Modified workbook saved as \"{outputFile}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }

        /// <summary>
        /// Creates a simple workbook with sample dates and a named range.
        /// This method is used only when the specified input file does not exist.
        /// </summary>
        private static void CreateDemoWorkbook(string filePath, string rangeName)
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Populate some dates (both recent and older than one year)
            ws.Cells["A1"].PutValue(DateTime.Now.AddMonths(-6));   // recent
            ws.Cells["A2"].PutValue(DateTime.Now.AddYears(-2));   // old
            ws.Cells["B1"].PutValue(DateTime.Now.AddDays(-10));   // recent
            ws.Cells["B2"].PutValue(DateTime.Now.AddYears(-3));   // old

            // Define the named range covering A1:B2
            int nameIndex = wb.Worksheets.Names.Add(rangeName);
            Name name = wb.Worksheets.Names[nameIndex];
            name.RefersTo = $"=Sheet1!$A$1:$B$2";

            wb.Save(filePath);
        }
    }
}