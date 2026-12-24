using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;
using AsposeRange = Aspose.Cells.Range;

namespace QueryTableToRegularTable
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source workbook that contains a query table.
            // Replace with an actual file path on your system.
            string sourcePath = "QueryTableSample.xlsx";

            // Path for the output workbook after conversion.
            string outputPath = "ConvertedToRegularTable.xlsx";

            try
            {
                // Verify that the source file exists.
                if (!File.Exists(sourcePath))
                {
                    Console.WriteLine($"Error: Source file \"{sourcePath}\" does not exist.");
                    return;
                }

                // Load the workbook.
                Workbook workbook = new Workbook(sourcePath);
                Worksheet worksheet = workbook.Worksheets[0];

                // Ensure that the worksheet contains at least one query table.
                if (worksheet.QueryTables.Count == 0)
                {
                    Console.WriteLine("Error: No query tables found in the first worksheet.");
                    return;
                }

                // Get the first query table.
                QueryTable queryTable = worksheet.QueryTables[0];
                Console.WriteLine($"Found QueryTable \"{queryTable.Name}\" with result range {queryTable.ResultRange.Name}.");

                // Retrieve the result range of the query table.
                AsposeRange resultRange = queryTable.ResultRange;

                // Determine the boundaries of the range.
                int firstRow = resultRange.FirstRow;
                int firstColumn = resultRange.FirstColumn;
                int lastRow = resultRange.FirstRow + resultRange.RowCount - 1;
                int lastColumn = resultRange.FirstColumn + resultRange.ColumnCount - 1;

                // Add a regular ListObject (Excel table) that covers the same area.
                int tableIndex = worksheet.ListObjects.Add(firstRow, firstColumn, lastRow, lastColumn, true);
                ListObject listObject = worksheet.ListObjects[tableIndex];

                // Preserve the original formatting by applying a non‑intrusive style.
                listObject.TableStyleType = TableStyleType.TableStyleLight1;

                // Remove the original query table.
                worksheet.QueryTables.RemoveAt(0);
                Console.WriteLine("QueryTable removed and replaced with a regular ListObject.");

                // Ensure the output directory exists.
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the modified workbook.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}