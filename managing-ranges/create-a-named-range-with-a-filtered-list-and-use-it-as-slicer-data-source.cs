// Title: Create a named range from a filtered Excel table and attach a slicer using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# create named range that references a filtered table column | Add a slicer to an Excel worksheet based on a ListObject column with Aspose.Cells .NET | Apply AutoFilter to a ListObject and use the filtered column as slicer source in C# | Generate an XLSX file with a named range and slicer using Aspose.Cells for .NET | C# Aspose.Cells example for table filter and slicer binding
// Tags: named range from ListObject column Aspose.Cells | slicer bound to table column Aspose.Cells | AutoFilter on Excel table Aspose.Cells | export XLSX with slicer Aspose.Cells | C# filtered table example Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Tables;
using Aspose.Cells.Slicers;

namespace AsposeCellsSlicerDemo
{
    // The sample program creates a new workbook, fills it with sample sales data, converts the range into an Excel table (ListObject) named "SalesData", applies an AutoFilter to display only rows where the Category is "Fruit", defines a named range "FilteredCategory" that references the table's Category column, adds a slicer linked to that column, and saves the workbook as an XLSX file using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                worksheet.Name = "DataSheet";

                // ------------------------------------------------------------
                // 1. Populate sample data (including a header row)
                // ------------------------------------------------------------
                // Header
                worksheet.Cells["A1"].PutValue("Category");
                worksheet.Cells["B1"].PutValue("SubCategory");
                worksheet.Cells["C1"].PutValue("Amount");
                worksheet.Cells["D1"].PutValue("Date");

                // Data rows
                string[,] data = new string[,]
                {
                    { "Fruit", "Apple",  "120", "2024-01-01" },
                    { "Fruit", "Banana", "80",  "2024-01-02" },
                    { "Fruit", "Orange", "150", "2024-01-03" },
                    { "Vegetable", "Carrot", "60", "2024-01-01" },
                    { "Vegetable", "Broccoli", "90", "2024-01-02" },
                    { "Vegetable", "Spinach", "70", "2024-01-03" }
                };

                for (int i = 0; i < data.GetLength(0); i++)
                {
                    for (int j = 0; j < data.GetLength(1); j++)
                    {
                        // Convert numeric strings to numbers where appropriate
                        if (j == 2 && double.TryParse(data[i, j], out double num))
                            worksheet.Cells[i + 2, j].PutValue(num);
                        else if (j == 3 && DateTime.TryParse(data[i, j], out DateTime dt))
                            worksheet.Cells[i + 2, j].PutValue(dt);
                        else
                            worksheet.Cells[i + 2, j].PutValue(data[i, j]);
                    }
                }

                // ------------------------------------------------------------
                // 2. Convert the range into a ListObject (Excel Table)
                // ------------------------------------------------------------
                // Table covers A1:D7 (header + 6 data rows)
                int tableIndex = worksheet.ListObjects.Add(0, 0, 6, 3, true);
                ListObject table = worksheet.ListObjects[tableIndex];
                table.DisplayName = "SalesData";
                table.ShowTableStyleFirstColumn = true;
                table.ShowTableStyleLastColumn = true;
                table.ShowTableStyleRowStripes = true;
                table.ShowTotals = true;
                table.ListColumns[2].TotalsCalculation = TotalsCalculation.Sum; // Sum of Amount column

                // ------------------------------------------------------------
                // 3. Apply an AutoFilter to show only "Fruit" rows
                // ------------------------------------------------------------
                if (table.AutoFilter != null)
                {
                    // Filter on the "Category" column (index 0) for value "Fruit"
                    table.AutoFilter.Filter(0, "Fruit");
                    // Refresh the worksheet's autofilter to apply the change
                    worksheet.AutoFilter.Refresh();
                }

                // ------------------------------------------------------------
                // 4. Create a named range that points to the filtered column
                // ------------------------------------------------------------
                int nameIdx = workbook.Worksheets.Names.Add("FilteredCategory");
                Name filteredName = workbook.Worksheets.Names[nameIdx];
                // Reference the whole column of the table (including header)
                filteredName.RefersTo = $"=SalesData[{table.ListColumns[0].Name}]";

                // ------------------------------------------------------------
                // 5. Add a slicer that uses the table column as its data source
                // ------------------------------------------------------------
                // Place the slicer starting at cell F2 (row index 1, column index 5)
                worksheet.Slicers.Add(table, table.ListColumns[0], 1, 5);

                // ------------------------------------------------------------
                // 6. Save the workbook
                // ------------------------------------------------------------
                string outputPath = "NamedRangeFilteredSlicerDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
