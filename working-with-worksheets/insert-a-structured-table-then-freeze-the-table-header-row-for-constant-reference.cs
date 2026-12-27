using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;   // Required for ListObject and TableStyleType

namespace TableWithFrozenHeaderDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Define paths
                string inputCsvPath = "input.csv";          // optional CSV source
                string outputPath = "TableWithFrozenHeader.xlsx";

                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate data: try to load from CSV, otherwise generate sample data
                try
                {
                    if (File.Exists(inputCsvPath))
                    {
                        // Load CSV data into the worksheet using LoadOptions
                        LoadOptions loadOptions = new LoadOptions(LoadFormat.Csv);
                        Workbook csvWorkbook = new Workbook(inputCsvPath, loadOptions);
                        sheet.Copy(csvWorkbook.Worksheets[0]);
                        Console.WriteLine($"Data loaded from '{inputCsvPath}'.");
                    }
                    else
                    {
                        // Generate sample data (header + 10 rows, 5 columns)
                        string[] headers = { "ID", "Name", "Category", "Quantity", "Price" };
                        for (int col = 0; col < headers.Length; col++)
                        {
                            cells[0, col].PutValue(headers[col]);
                        }

                        Random rnd = new Random();
                        for (int row = 1; row <= 10; row++)
                        {
                            cells[row, 0].PutValue(row);                                 // ID
                            cells[row, 1].PutValue($"Item {row}");                       // Name
                            cells[row, 2].PutValue($"Category {rnd.Next(1, 4)}");       // Category
                            cells[row, 3].PutValue(rnd.Next(1, 100));                    // Quantity
                            cells[row, 4].PutValue(Math.Round(rnd.NextDouble() * 100, 2)); // Price
                        }

                        Console.WriteLine("Sample data generated.");
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine("Error while loading or generating data:");
                    Console.WriteLine(ex.Message);
                }

                // Determine the used range to define the table boundaries
                int maxRow = cells.MaxDataRow;
                int maxCol = cells.MaxDataColumn;

                // Add a structured table (ListObject) covering the used range
                // Parameters: firstRow, firstColumn, totalRows, totalColumns, hasHeaders
                int tableIndex = sheet.ListObjects.Add(0, 0, maxRow + 1, maxCol + 1, true);
                ListObject table = sheet.ListObjects[tableIndex];

                // Optional: assign a built‑in table style if the API supports it
                // Uncomment the following line if your Aspose.Cells version includes the TableStyle property
                // table.TableStyle = TableStyleType.TableStyleMedium2;

                // Freeze the header row (row index 0) so it stays visible while scrolling
                // FreezePanes(row, column, freezedRows, freezedColumns)
                sheet.FreezePanes(1, 0, 1, 0);

                // Save the workbook
                try
                {
                    workbook.Save(outputPath);
                    Console.WriteLine($"Workbook saved to '{outputPath}'.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine("Error while saving the workbook:");
                    Console.WriteLine(ex.Message);
                }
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