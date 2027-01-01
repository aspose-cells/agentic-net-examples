using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;   // Required for ListObject
using AsposeRange = Aspose.Cells.Range; // Alias to avoid conflict with System.Range

namespace ApplyCurrencyFormat
{
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file paths
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            try
            {
                Workbook workbook;

                // Load existing workbook if it exists; otherwise create a new one with sample data
                if (File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a new workbook with sample data.");
                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];
                    ws.Name = "Data";

                    // Populate sample data
                    ws.Cells["A1"].PutValue("Item");
                    ws.Cells["B1"].PutValue("Price");
                    ws.Cells["A2"].PutValue("Apple");
                    ws.Cells["B2"].PutValue(2.5);
                    ws.Cells["A3"].PutValue("Orange");
                    ws.Cells["B3"].PutValue(1.8);
                    ws.Cells["A4"].PutValue("Banana");
                    ws.Cells["B4"].PutValue(3.25);

                    // Create a table covering the data range (A1:B4)
                    int firstRow = 0;          // zero‑based index
                    int firstColumn = 0;
                    int totalRows = 4;
                    int totalColumns = 2;
                    int tableIndex = ws.ListObjects.Add(firstRow, firstColumn,
                                                        firstRow + totalRows - 1,
                                                        firstColumn + totalColumns - 1,
                                                        true);
                    ListObject table = ws.ListObjects[tableIndex];
                    table.DisplayName = "Products";
                }

                // Access the first worksheet (or the one that contains the table)
                Worksheet worksheet = workbook.Worksheets[0];

                // Ensure the worksheet contains at least one table
                if (worksheet.ListObjects.Count == 0)
                {
                    Console.WriteLine("No table (ListObject) found in the worksheet. Exiting.");
                    return;
                }

                ListObject listObject = worksheet.ListObjects[0];
                Console.WriteLine($"Applying currency format to column \"{listObject.DisplayName}\" column index {listObject.DataRange.FirstColumn + 2}...");

                // Determine the column index that holds numeric values (second column in this example)
                int numericColumnIndex = listObject.DataRange.FirstColumn + 1; // zero‑based

                // Build the range that covers the entire data column (excluding header)
                int firstDataRow = listObject.DataRange.FirstRow + 1; // skip header row
                int lastDataRow = listObject.DataRange.FirstRow + listObject.DataRange.RowCount - 1;
                int rowCount = lastDataRow - firstDataRow + 1;

                // Create a style with a custom currency format (US dollars)
                Style currencyStyle = workbook.CreateStyle();
                currencyStyle.Custom = "$#,##0.00";

                // Apply only the number format to the target column range
                StyleFlag flag = new StyleFlag { NumberFormat = true };
                AsposeRange targetRange = worksheet.Cells.CreateRange(firstDataRow, numericColumnIndex, rowCount, 1);
                targetRange.ApplyStyle(currencyStyle, flag);

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\" with currency formatting applied.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}