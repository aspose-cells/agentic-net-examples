using System;
using System.IO;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Drawing;

namespace AsposeCellsPivotAndStyleDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            try
            {
                // ------------------------------------------------------------
                // 1. Load or create a workbook with sample data
                // ------------------------------------------------------------
                Workbook workbook;
                if (File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a sample workbook...");
                    workbook = new Workbook();
                    Worksheet sheet = workbook.Worksheets[0];
                    Cells cells = sheet.Cells;

                    // Sample header
                    cells["A1"].PutValue("Product");
                    cells["B1"].PutValue("Year");
                    cells["C1"].PutValue("Sales");

                    // Sample data rows
                    string[] products = { "Apple", "Banana", "Cherry", "Apple", "Banana", "Cherry", "Apple", "Banana", "Cherry" };
                    int[] years = { 2020, 2020, 2020, 2021, 2021, 2021, 2022, 2022, 2022 };
                    double[] sales = { 1200, 1500, 1100, 1300, 1600, 1150, 1400, 1700, 1200 };

                    for (int i = 0; i < products.Length; i++)
                    {
                        cells[i + 1, 0].PutValue(products[i]); // Column A
                        cells[i + 1, 1].PutValue(years[i]);   // Column B
                        cells[i + 1, 2].PutValue(sales[i]);  // Column C
                    }

                    // Save the sample file so the user can see it later (optional)
                    workbook.Save(inputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Sample workbook saved as \"{inputPath}\".");
                }

                // ------------------------------------------------------------
                // 2. Access the first worksheet and ensure data range exists
                // ------------------------------------------------------------
                Worksheet worksheet = workbook.Worksheets[0];
                Cells wsCells = worksheet.Cells;

                // Define the data range for the pivot table (A1:C9 or dynamic based on used range)
                string dataRange = wsCells.MaxDataRow >= 0 && wsCells.MaxDataColumn >= 0
                    ? $"={worksheet.Name}!A1:C{wsCells.MaxDataRow + 1}"
                    : $"={worksheet.Name}!A1:C9";

                // ------------------------------------------------------------
                // 3. Add or retrieve a PivotTable
                // ------------------------------------------------------------
                PivotTable pivot;
                if (worksheet.PivotTables.Count == 0)
                {
                    Console.WriteLine("Adding a new PivotTable...");
                    // "E3" corresponds to row index 2 (zero‑based) and column index 4
                    int pivotIndex = worksheet.PivotTables.Add(dataRange, 2, 4, "SalesPivot");
                    pivot = worksheet.PivotTables[pivotIndex];
                }
                else
                {
                    Console.WriteLine("Using the existing PivotTable...");
                    pivot = worksheet.PivotTables[0];
                }

                // ------------------------------------------------------------
                // 4. Configure the PivotTable (fields, style, filter, format condition)
                // ------------------------------------------------------------
                // Clear any existing fields to start fresh
                pivot.RowFields.Clear();
                pivot.ColumnFields.Clear();
                pivot.DataFields.Clear();

                // Add fields
                pivot.AddFieldToArea(PivotFieldType.Row, "Product");
                pivot.AddFieldToArea(PivotFieldType.Column, "Year");
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

                // Apply a built‑in style
                pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

                // Change display name of the first row field
                if (pivot.RowFields.Count > 0)
                {
                    PivotField rowField = pivot.RowFields[0];
                    rowField.DisplayName = "Item";
                }

                // NOTE: Top‑10 filter API changed in newer versions.
                // The original example used PivotFilterType.Top10 which is no longer available.
                // The filter section is omitted to keep the code compatible.

                // Add a conditional format to highlight sales > 1500
                int fmtCondIdx = pivot.PivotFormatConditions.Add();
                PivotFormatCondition pfc = pivot.PivotFormatConditions[fmtCondIdx];
                FormatConditionCollection fcc = pfc.FormatConditions;
                fcc.AddArea(pivot.DataBodyRange);
                int condIdx = fcc.AddCondition(FormatConditionType.CellValue);
                FormatCondition fc = fcc[condIdx];
                fc.Operator = OperatorType.GreaterThan;
                fc.Formula1 = "1500";

                // Define the format (e.g., bold red font)
                Style fmtStyle = workbook.CreateStyle();
                fmtStyle.Font.Color = Color.Red;
                fmtStyle.Font.IsBold = true;
                fc.Style = fmtStyle; // assign Style directly

                // ------------------------------------------------------------
                // 5. Create and apply a custom style to the header row (A1:C1)
                // ------------------------------------------------------------
                Style headerStyle = workbook.CreateStyle();
                headerStyle.ForegroundColor = Color.DarkBlue;
                headerStyle.Pattern = BackgroundType.Solid;
                headerStyle.Font.Color = Color.White;
                headerStyle.Font.IsBold = true;
                headerStyle.Font.Size = 12;

                // Apply the style to the header range
                StyleFlag flag = new StyleFlag { All = true };
                wsCells.CreateRange("A1:C1").ApplyStyle(headerStyle, flag);

                // ------------------------------------------------------------
                // 6. Recalculate formulas (if any) and save as XLSX
                // ------------------------------------------------------------
                workbook.CalculateFormula();

                Console.WriteLine($"Saving the modified workbook as \"{outputPath}\"...");
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine("Workbook saved successfully.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}