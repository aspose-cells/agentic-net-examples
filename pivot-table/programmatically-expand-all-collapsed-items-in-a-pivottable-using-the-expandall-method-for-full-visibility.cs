// Title: Expand all collapsed rows and columns in an Excel PivotTable with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells expand all rows in a pivot table | How to set ShowAllItems for pivot column fields using Aspose.Cells | Refresh pivot cache after expanding items in an Excel pivot with Aspose.Cells | Programmatically expand collapsed items in a PivotTable using Aspose.Cells .NET | Aspose.Cells calculate pivot data after expanding fields in C#
// Tags: Aspose.Cells expand pivot items C# | ShowAllItems property pivot table Aspose.Cells | refresh pivot cache Aspose.Cells .NET | calculate pivot data Aspose.Cells | expand all row fields Aspose.Cells | expand all column fields Aspose.Cells | Excel pivot table expansion Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace ExpandAllPivotTableDemo
{
    // The example loads an existing workbook (or creates a sample one), iterates through each PivotTable, sets ShowAllItems = true for every row and column field to expand collapsed items, refreshes the pivot cache, recalculates the data, and saves the workbook with all pivot items fully visible.
    class Program
    {
        static void Main(string[] args)
        {
            const string inputPath = "PivotInput.xlsx";
            const string outputPath = "PivotExpanded.xlsx";

            try
            {
                Workbook workbook;

                // Load existing workbook or create a sample one.
                if (File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a sample workbook with a pivot table.");
                    workbook = CreateSampleWorkbookWithPivot();
                    workbook.Save(inputPath);
                    Console.WriteLine($"Sample workbook saved to \"{inputPath}\".");
                }

                // Process each pivot table – expand all collapsed items.
                Worksheet sheet = workbook.Worksheets[0];
                PivotTableCollection pivots = sheet.PivotTables;

                if (pivots.Count == 0)
                {
                    Console.WriteLine("No pivot tables found in the workbook. Exiting.");
                    return;
                }

                foreach (PivotTable pivot in pivots)
                {
                    Console.WriteLine($"Expanding all items in pivot table \"{pivot.Name}\"...");

                    // Expand all row fields.
                    foreach (PivotField rowField in pivot.RowFields)
                    {
                        rowField.ShowAllItems = true;
                    }

                    // Expand all column fields.
                    foreach (PivotField colField in pivot.ColumnFields)
                    {
                        colField.ShowAllItems = true;
                    }

                    // Refresh the pivot cache and recalculate data.
                    pivot.PivotCache?.Refresh();
                    pivot.CalculateData();
                }

                workbook.Save(outputPath);
                Console.WriteLine($"All pivot tables expanded and workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        private static Workbook CreateSampleWorkbookWithPivot()
        {
            try
            {
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];
                Cells cells = ws.Cells;

                // Sample data.
                string[,] data = new string[,]
                {
                    { "Fruit", "Year", "Amount" },
                    { "Grape", "2020", "50" },
                    { "Blueberry", "2020", "60" },
                    { "Kiwi", "2020", "70" },
                    { "Cherry", "2020", "80" },
                    { "Grape", "2021", "90" },
                    { "Blueberry", "2021", "100" },
                    { "Kiwi", "2021", "110" },
                    { "Cherry", "2021", "120" }
                };

                for (int r = 0; r < data.GetLength(0); r++)
                    for (int c = 0; c < data.GetLength(1); c++)
                        cells[r, c].Value = data[r, c];

                // Add a pivot table using the correct overload.
                PivotTableCollection pivots = ws.PivotTables;
                // Place the pivot table at row 4, column 4 (E5).
                int pivotIndex = pivots.Add("=Sheet1!A1:C9", 4, 4, "SamplePivot");
                PivotTable pivot = pivots[pivotIndex];

                // Configure fields.
                pivot.AddFieldToArea(PivotFieldType.Row, "Fruit");
                pivot.AddFieldToArea(PivotFieldType.Column, "Year");
                pivot.AddFieldToArea(PivotFieldType.Data, "Amount");
                pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium10;

                // Refresh cache and calculate data.
                pivot.PivotCache?.Refresh();
                pivot.CalculateData();

                // Initially collapse the first row field by hiding its items.
                if (pivot.RowFields.Count > 0)
                    pivot.RowFields[0].ShowAllItems = false;

                return wb;
            }
            catch (Exception ex)
            {
                Console.WriteLine("Failed to create sample workbook:");
                Console.WriteLine(ex.Message);
                throw;
            }
        }
    }
}
