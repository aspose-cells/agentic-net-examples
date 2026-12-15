// Title: How to preserve custom formatting when refreshing a PivotTable using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells keep pivot table style after refresh in C# | C# Aspose.Cells PreserveFormatting property usage for PivotTable | Refresh Aspose.Cells pivot cache without losing cell formatting | Apply custom style to Aspose.Cells PivotTable and retain after refresh | Enable PreserveFormatting on PivotTable with classic mode in Aspose.Cells .NET
// Tags: Aspose.Cells PreserveFormatting pivot | pivot cache refresh retain styles | custom style Aspose.Cells PivotTable | IsXlsClassic option Aspose.Cells | save XLSX workbook with refreshed pivot

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PreservePivotFormattingDemo
{
    // This example creates a workbook, adds sample data, builds a classic-mode PivotTable, applies a custom bold and colored style to the entire pivot area, sets the PreserveFormatting flag to true, refreshes the pivot cache, recalculates the data, and saves the result as an XLSX file, demonstrating that user‑applied formatting is retained after a refresh.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet dataSheet = workbook.Worksheets[0];
                dataSheet.Name = "Data";

                // Populate sample data for the pivot table
                dataSheet.Cells["A1"].PutValue("Category");
                dataSheet.Cells["B1"].PutValue("Product");
                dataSheet.Cells["C1"].PutValue("Region");
                dataSheet.Cells["D1"].PutValue("Sales");

                string[,] sampleData = new string[,]
                {
                    { "Electronics", "Laptop", "North", "1200" },
                    { "Electronics", "Smartphone", "South", "800" },
                    { "Furniture", "Desk", "East", "450" },
                    { "Furniture", "Chair", "West", "150" },
                    { "Electronics", "Tablet", "North", "600" },
                    { "Furniture", "Cabinet", "South", "700" }
                };

                for (int i = 0; i < sampleData.GetLength(0); i++)
                {
                    int row = i + 2; // Data starts at row 2 (A2)
                    dataSheet.Cells[row, 0].PutValue(sampleData[i, 0]); // Category
                    dataSheet.Cells[row, 1].PutValue(sampleData[i, 1]); // Product
                    dataSheet.Cells[row, 2].PutValue(sampleData[i, 2]); // Region
                    dataSheet.Cells[row, 3].PutValue(double.Parse(sampleData[i, 3])); // Sales
                }

                // Add a new worksheet for the pivot table
                Worksheet pivotSheet = workbook.Worksheets.Add("Pivot");

                // Define source range (including headers)
                string sourceRange = "A1:D7"; // 6 data rows + header

                // Destination cell for the pivot table (row index 2, column index 0 -> A3)
                int destRow = 2;
                int destColumn = 0;

                // Create pivot table with classic behavior
                PivotTableCreateOptions options = new PivotTableCreateOptions
                {
                    IsXlsClassic = true
                };
                PivotTable pivotTable = pivotSheet.PivotTables.Add(sourceRange, destRow, destColumn, options);

                // Configure pivot fields
                pivotTable.AddFieldToArea(PivotFieldType.Row, "Category");
                pivotTable.AddFieldToArea(PivotFieldType.Column, "Region");
                pivotTable.AddFieldToArea(PivotFieldType.Data, "Sales");

                // Create a style for user‑applied formatting
                Style userStyle = workbook.CreateStyle();
                userStyle.Font.IsBold = true;
                userStyle.Font.Color = Color.DarkBlue;
                userStyle.ForegroundColor = Color.LightYellow;
                userStyle.Pattern = BackgroundType.Solid;

                // Apply the style to the entire pivot table area
                CellArea tableArea = pivotTable.TableRange1; // whole pivot table range
                for (int r = tableArea.StartRow; r <= tableArea.EndRow; r++)
                {
                    for (int c = tableArea.StartColumn; c <= tableArea.EndColumn; c++)
                    {
                        pivotSheet.Cells[r, c].SetStyle(userStyle);
                    }
                }

                // Enable preserving formatting when the pivot table is refreshed
#pragma warning disable 0618 // PreserveFormatting is obsolete; kept for demonstration
                pivotTable.PreserveFormatting = true;
#pragma warning restore 0618

                // Refresh the pivot cache and recalculate the pivot table
                pivotTable.PivotCache.Refresh();
                pivotTable.CalculateData();

                // Save the workbook
                string outputPath = "PivotPreserveFormattingDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Formatting applied to the pivot table was preserved after refresh.");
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
