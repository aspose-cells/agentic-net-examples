using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsPivotExample
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Define file names
                string sourceFile = "source.xlsx";
                string outputFile = "output.xlsx";

                Workbook workbook;

                // Load existing workbook if it exists, otherwise create a new one with sample data
                if (File.Exists(sourceFile))
                {
                    Console.WriteLine($"Loading workbook from \"{sourceFile}\"...");
                    workbook = new Workbook(sourceFile);
                }
                else
                {
                    Console.WriteLine($"\"{sourceFile}\" not found. Creating a new workbook with sample data.");
                    workbook = new Workbook();
                    Worksheet sourceSheet = workbook.Worksheets[0];
                    sourceSheet.Name = "Data";

                    // Populate sample data (A1:C9)
                    sourceSheet.Cells["A1"].Value = "Fruit";
                    sourceSheet.Cells["B1"].Value = "Year";
                    sourceSheet.Cells["C1"].Value = "Amount";

                    string[] fruits = { "Grape", "Blueberry", "Kiwi", "Cherry", "Grape", "Blueberry", "Kiwi", "Cherry" };
                    int[] years = { 2020, 2020, 2020, 2020, 2021, 2021, 2021, 2021 };
                    int[] amounts = { 50, 60, 70, 80, 90, 100, 110, 120 };

                    for (int i = 0; i < fruits.Length; i++)
                    {
                        int row = i + 2; // Data starts at row 2 (1‑based)
                        sourceSheet.Cells[row - 1, 0].Value = fruits[i];
                        sourceSheet.Cells[row - 1, 1].Value = years[i];
                        sourceSheet.Cells[row - 1, 2].Value = amounts[i];
                    }

                    // Save the source workbook for reference (optional)
                    workbook.Save(sourceFile);
                    Console.WriteLine($"Sample source workbook saved as \"{sourceFile}\".");
                }

                // Ensure we have at least one worksheet with data
                Worksheet dataSheet = workbook.Worksheets[0];
                if (dataSheet == null)
                {
                    throw new InvalidOperationException("The workbook does not contain a source worksheet.");
                }

                // Add a new worksheet that will host the pivot table
                Worksheet pivotSheet = workbook.Worksheets.Add("PivotReport");

                // Determine the used range dynamically (use fully qualified Aspose.Cells.Range)
                Aspose.Cells.Range usedRange = dataSheet.Cells.MaxDisplayRange;
                int startRow = usedRange.FirstRow;
                int endRow = usedRange.FirstRow + usedRange.RowCount - 1;
                int startCol = usedRange.FirstColumn;
                int endCol = usedRange.FirstColumn + usedRange.ColumnCount - 1;

                string startColLetter = CellsHelper.ColumnIndexToName(startCol);
                string endColLetter = CellsHelper.ColumnIndexToName(endCol);

                // Build the source data range string (e.g., 'Data'!A1:C9)
                string sourceRange = $"'{dataSheet.Name}'!{startColLetter}{startRow + 1}:{endColLetter}{endRow + 1}";

                // Add the pivot table to the new worksheet at cell A1 using the overload that returns a PivotTable
                PivotTableCollection pivotTables = pivotSheet.PivotTables;
                PivotTableCreateOptions options = new PivotTableCreateOptions { IsXlsClassic = true };
                PivotTable pivotTable = pivotTables.Add(sourceRange, 0, 0, options);

                // Configure the pivot fields (using column names)
                pivotTable.AddFieldToArea(PivotFieldType.Row, "Fruit");
                pivotTable.AddFieldToArea(PivotFieldType.Column, "Year");
                pivotTable.AddFieldToArea(PivotFieldType.Data, "Amount");

                // Apply a built‑in style
                pivotTable.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium10;

                // Refresh and calculate the pivot data
                pivotTable.PivotCache.Refresh();
                pivotTable.CalculateData();

                // Save the workbook with the new pivot table
                workbook.Save(outputFile);
                Console.WriteLine($"Pivot table created successfully and saved as \"{outputFile}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the pivot table:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}