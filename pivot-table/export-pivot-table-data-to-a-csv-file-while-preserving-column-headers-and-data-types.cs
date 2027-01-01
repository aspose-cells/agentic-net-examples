// Title: Export an Aspose.Cells pivot table to CSV while preserving column headers and data types (C#)
// Common Searches: C# Aspose.Cells export pivot table to CSV with headers | preserve data types when saving Aspose.Cells pivot table as CSV | copy pivot table range to new workbook before CSV export Aspose.Cells | Aspose.Cells TxtSaveOptions DisplayStyle for CSV output of pivot tables | export pivot table data area to CSV file using Aspose.Cells in .NET | save pivot table as CSV without losing numeric formatting Aspose.Cells
// Tags: Aspose.Cells pivot table CSV export | preserve column headers CSV Aspose.Cells | retain data types CSV Aspose.Cells | TxtSaveOptions DisplayStyle formatting | copy pivot table range to workbook | C# export pivot table to CSV | Aspose.Cells SaveFormat.Csv options

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotExportToCsv
{
    // The example creates a workbook with sample data, builds a pivot table, copies the full pivot table range (including headers) to a new workbook, and saves it as a CSV file using TxtSaveOptions with DisplayStyle formatting to keep column headers and original data types intact.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to the output CSV file
                string csvOutputPath = "PivotTableExport.csv";

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(csvOutputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // -----------------------------------------------------------------
                // 1. Create a sample workbook with data and a pivot table
                // -----------------------------------------------------------------
                Workbook sourceWorkbook = new Workbook();
                Worksheet dataSheet = sourceWorkbook.Worksheets[0];
                Cells dataCells = dataSheet.Cells;

                // Populate sample data (headers + rows)
                dataCells["A1"].PutValue("Category");
                dataCells["B1"].PutValue("Product");
                dataCells["C1"].PutValue("Quantity");
                dataCells["D1"].PutValue("Price");

                object[,] sample = {
                    { "Fruit", "Apple",  120, 1.20 },
                    { "Fruit", "Banana", 150, 0.80 },
                    { "Fruit", "Orange", 100, 1.00 },
                    { "Veg",   "Carrot", 200, 0.60 },
                    { "Veg",   "Tomato", 180, 0.90 }
                };

                for (int i = 0; i < sample.GetLength(0); i++)
                {
                    dataCells[i + 1, 0].PutValue(sample[i, 0]); // Category
                    dataCells[i + 1, 1].PutValue(sample[i, 1]); // Product
                    dataCells[i + 1, 2].PutValue(sample[i, 2]); // Quantity
                    dataCells[i + 1, 3].PutValue(sample[i, 3]); // Price
                }

                // -----------------------------------------------------------------
                // 2. Add a pivot table based on the sample data
                // -----------------------------------------------------------------
                Worksheet pivotSheet = sourceWorkbook.Worksheets[sourceWorkbook.Worksheets.Add()];
                // Use the non‑obsolete overload that returns a PivotTable directly
                PivotTableCreateOptions createOptions = new PivotTableCreateOptions
                {
                    IsXlsClassic = true   // Preserve classic behavior
                };
                PivotTable pivotTable = pivotSheet.PivotTables.Add("A1:D6", 0, 0, createOptions);

                // Add fields: Category as row, Product as column, Sum of Quantity as data
                pivotTable.AddFieldToArea(PivotFieldType.Row, 0);      // Category
                pivotTable.AddFieldToArea(PivotFieldType.Column, 1);   // Product
                pivotTable.AddFieldToArea(PivotFieldType.Data, 2);    // Quantity

                // Refresh and calculate the pivot table
                pivotTable.PivotCache.Refresh();   // Replaces obsolete RefreshData()
                pivotTable.CalculateData();

                // -----------------------------------------------------------------
                // 3. Determine the full range of the pivot table (including headers)
                // -----------------------------------------------------------------
                CellArea pivotArea = pivotTable.TableRange1;   // Correct property

                // -----------------------------------------------------------------
                // 4. Copy the pivot table range to a new workbook (single sheet)
                // -----------------------------------------------------------------
                Workbook exportWorkbook = new Workbook();
                Worksheet exportSheet = exportWorkbook.Worksheets[0];
                Cells exportCells = exportSheet.Cells;

                for (int r = pivotArea.StartRow; r <= pivotArea.EndRow; r++)
                {
                    for (int c = pivotArea.StartColumn; c <= pivotArea.EndColumn; c++)
                    {
                        Cell srcCell = pivotSheet.Cells[r, c];
                        Cell destCell = exportCells[r - pivotArea.StartRow, c - pivotArea.StartColumn];
                        destCell.PutValue(srcCell.Value);
                    }
                }

                // -----------------------------------------------------------------
                // 5. Save the exported data as CSV while preserving data types
                // -----------------------------------------------------------------
                TxtSaveOptions saveOptions = new TxtSaveOptions(SaveFormat.Csv)
                {
                    ExportAllSheets = false,
                    ExportArea = new CellArea
                    {
                        StartRow = 0,
                        EndRow = exportSheet.Cells.MaxDataRow,
                        StartColumn = 0,
                        EndColumn = exportSheet.Cells.MaxDataColumn
                    },
                    FormatStrategy = CellValueFormatStrategy.DisplayStyle,
                    QuoteType = TxtValueQuoteType.Normal
                };

                exportWorkbook.Save(csvOutputPath, saveOptions);

                Console.WriteLine($"Pivot table data exported successfully to '{csvOutputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
