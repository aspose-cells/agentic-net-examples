using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace BatchPivotTablesDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Number of worksheets to create
                int sheetCount = 3;

                // Sample data definitions
                string[] categories = { "Fruit", "Vegetable", "Beverage", "Snack" };
                int[] years = { 2020, 2021, 2022 };
                Random rnd = new Random();

                // Create worksheets and fill them with data
                for (int i = 0; i < sheetCount; i++)
                {
                    try
                    {
                        Worksheet ws;
                        if (i == 0)
                        {
                            // First worksheet already exists
                            ws = workbook.Worksheets[0];
                        }
                        else
                        {
                            // Add returns the index of the new sheet
                            int newIndex = workbook.Worksheets.Add();
                            ws = workbook.Worksheets[newIndex];
                        }

                        ws.Name = $"Sheet{i + 1}";

                        // Write headers
                        ws.Cells["A1"].Value = "Category";
                        ws.Cells["B1"].Value = "Year";
                        ws.Cells["C1"].Value = "Amount";

                        int row = 1;
                        // Populate 30 rows of sample data
                        for (int r = 0; r < 30; r++)
                        {
                            ws.Cells[row, 0].Value = categories[r % categories.Length];
                            ws.Cells[row, 1].Value = years[r % years.Length];
                            ws.Cells[row, 2].Value = rnd.Next(10, 200);
                            row++;
                        }
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Error while creating data for worksheet {i + 1}: {ex.Message}");
                    }
                }

                // Loop over each worksheet and create a PivotTable
                for (int i = 0; i < workbook.Worksheets.Count; i++)
                {
                    try
                    {
                        Worksheet ws = workbook.Worksheets[i];
                        PivotTableCollection pivots = ws.PivotTables;

                        // Define source data range (A1:C31) – adjust row count if needed
                        string sourceRange = $"=Sheet{i + 1}!A1:C31";

                        // Destination cell for the PivotTable (E5)
                        string destCell = "E5";

                        // Add the PivotTable (using overload that returns the index)
                        int pivotIndex = pivots.Add(sourceRange, destCell, $"PivotTable_{i + 1}");
                        PivotTable pivot = pivots[pivotIndex];

                        // Configure the PivotTable fields
                        pivot.AddFieldToArea(PivotFieldType.Row, 0);    // Category
                        pivot.AddFieldToArea(PivotFieldType.Column, 1); // Year
                        pivot.AddFieldToArea(PivotFieldType.Data, 2);   // Amount

                        // Apply a built‑in style
                        pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

                        // Refresh the cache and calculate data
                        pivot.PivotCache.Refresh();
                        pivot.CalculateData();

                        Console.WriteLine($"Created PivotTable 'PivotTable_{i + 1}' on worksheet '{ws.Name}'.");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Error while creating pivot table on worksheet {i + 1}: {ex.Message}");
                    }
                }

                // Save the workbook
                string outputPath = "BatchPivotTables.xlsx";
                try
                {
                    // Ensure the directory exists (if a directory part is present)
                    string directory = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                    if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
                    {
                        Directory.CreateDirectory(directory);
                    }

                    workbook.Save(outputPath);
                    Console.WriteLine($"Workbook saved to '{outputPath}'.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error while saving workbook: {ex.Message}");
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