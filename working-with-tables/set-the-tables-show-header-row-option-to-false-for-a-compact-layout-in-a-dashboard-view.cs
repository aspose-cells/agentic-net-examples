using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace AsposeCellsDashboardDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output workbooks
            string inputPath = "DashboardInput.xlsx";
            string outputPath = "DashboardView.xlsx";

            Workbook workbook = null;

            try
            {
                // Load existing workbook if it exists; otherwise create a new one
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from '{inputPath}'.");
                }
                else
                {
                    workbook = new Workbook();
                    Worksheet sheet = workbook.Worksheets[0];
                    sheet.Name = "Dashboard";

                    // Populate sample data (A1:C5)
                    sheet.Cells["A1"].PutValue("Product");
                    sheet.Cells["B1"].PutValue("Category");
                    sheet.Cells["C1"].PutValue("Sales");

                    sheet.Cells["A2"].PutValue("Apple");
                    sheet.Cells["B2"].PutValue("Fruit");
                    sheet.Cells["C2"].PutValue(1200);

                    sheet.Cells["A3"].PutValue("Carrot");
                    sheet.Cells["B3"].PutValue("Vegetable");
                    sheet.Cells["C3"].PutValue(800);

                    sheet.Cells["A4"].PutValue("Banana");
                    sheet.Cells["B4"].PutValue("Fruit");
                    sheet.Cells["C4"].PutValue(950);

                    sheet.Cells["A5"].PutValue("Broccoli");
                    sheet.Cells["B5"].PutValue("Vegetable");
                    sheet.Cells["C5"].PutValue(670);

                    // Add a table (ListObject) covering the data range.
                    // The last parameter indicates that the range has a header row.
                    int firstRow = 0;      // zero‑based index
                    int firstColumn = 0;
                    int totalRows = 5;     // includes header row
                    int totalColumns = 3;
                    int tableIndex = sheet.ListObjects.Add(firstRow, firstColumn, totalRows, totalColumns, true);
                    ListObject table = sheet.ListObjects[tableIndex];
                    table.DisplayName = "SalesTable";

                    // Apply a built‑in style (optional)
                    table.TableStyleType = TableStyleType.TableStyleMedium2;

                    Console.WriteLine("Created a new workbook with a sample table.");
                }

                // Retrieve the first table from the first worksheet
                Worksheet ws = workbook.Worksheets[0];
                if (ws.ListObjects.Count == 0)
                {
                    Console.WriteLine("No tables found in the worksheet. Exiting.");
                    return;
                }

                ListObject targetTable = ws.ListObjects[0];

                // ------------------------------------------------------------
                // Task: Set the table's ShowHeaderRow option to false for a
                // compact layout in a dashboard view.
                // ------------------------------------------------------------

                // Hide the header row
                targetTable.ShowHeaderRow = false;
                Console.WriteLine($"Table '{targetTable.DisplayName}' ShowHeaderRow set to false.");

                // Adjust visual aspects for a more compact appearance
                targetTable.ShowTableStyleFirstColumn = false;
                targetTable.ShowTableStyleLastColumn = false;
                // Optionally, turn off banded rows/columns:
                // targetTable.ShowTableStyleRowStripes = false;
                // targetTable.ShowTableStyleColumnStripes = false;
                Console.WriteLine("Adjusted table visual settings for a compact layout.");

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
            finally
            {
                // Dispose the workbook if it implements IDisposable
                if (workbook != null)
                {
                    workbook.Dispose();
                }
            }
        }
    }
}