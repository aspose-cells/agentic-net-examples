using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace UnionRangePivotDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Initialize a new workbook
                Workbook workbook = new Workbook();

                // -------------------------------------------------
                // 1. Prepare worksheets
                // -------------------------------------------------
                // First worksheet will hold the source data for the pivot table
                Worksheet dataSheet = workbook.Worksheets[0];
                dataSheet.Name = "DataSheet";

                // Add a second worksheet that will be part of the union range
                Worksheet extraSheet = workbook.Worksheets.Add("AdditionalSheet");

                // Add a third worksheet to extend the union range
                Worksheet thirdSheet = workbook.Worksheets.Add("ThirdSheet");

                // -------------------------------------------------
                // 2. Populate initial data in DataSheet (A1:C5)
                // -------------------------------------------------
                dataSheet.Cells["A1"].Value = "Fruit";
                dataSheet.Cells["B1"].Value = "Year";
                dataSheet.Cells["C1"].Value = "Amount";

                string[] fruits = { "Apple", "Banana", "Cherry", "Date", "Elderberry" };
                int[] years = { 2020, 2020, 2020, 2020, 2020 };
                int[] amounts = { 50, 60, 70, 80, 90 };

                for (int i = 0; i < fruits.Length; i++)
                {
                    int row = i + 2; // Data starts at row 2 (1‑based)
                    dataSheet.Cells[row, 0].Value = fruits[i];
                    dataSheet.Cells[row, 1].Value = years[i];
                    dataSheet.Cells[row, 2].Value = amounts[i];
                }

                // -------------------------------------------------
                // 3. Populate data in AdditionalSheet (A1:C3)
                // -------------------------------------------------
                extraSheet.Cells["A1"].Value = "Fruit";
                extraSheet.Cells["B1"].Value = "Year";
                extraSheet.Cells["C1"].Value = "Amount";

                string[] extraFruits = { "Fig", "Grape", "Honeydew" };
                int[] extraYears = { 2021, 2021, 2021 };
                int[] extraAmounts = { 100, 110, 120 };

                for (int i = 0; i < extraFruits.Length; i++)
                {
                    int row = i + 2;
                    extraSheet.Cells[row, 0].Value = extraFruits[i];
                    extraSheet.Cells[row, 1].Value = extraYears[i];
                    extraSheet.Cells[row, 2].Value = extraAmounts[i];
                }

                // -------------------------------------------------
                // 4. Populate data in ThirdSheet (A1:C3)
                // -------------------------------------------------
                thirdSheet.Cells["A1"].Value = "Fruit";
                thirdSheet.Cells["B1"].Value = "Year";
                thirdSheet.Cells["C1"].Value = "Amount";

                string[] thirdFruits = { "Kiwi", "Lemon", "Mango" };
                int[] thirdYears = { 2022, 2022, 2022 };
                int[] thirdAmounts = { 130, 140, 150 };

                for (int i = 0; i < thirdFruits.Length; i++)
                {
                    int row = i + 2;
                    thirdSheet.Cells[row, 0].Value = thirdFruits[i];
                    thirdSheet.Cells[row, 1].Value = thirdYears[i];
                    thirdSheet.Cells[row, 2].Value = thirdAmounts[i];
                }

                // -------------------------------------------------
                // 5. Create a PivotTable based on the initial range A1:C5
                // -------------------------------------------------
                int pivotIndex = dataSheet.PivotTables.Add("DataSheet!A1:C5", "E1", "PivotTable1");
                PivotTable pivot = dataSheet.PivotTables[pivotIndex];

                // Configure fields
                pivot.AddFieldToArea(PivotFieldType.Row, "Fruit");
                pivot.AddFieldToArea(PivotFieldType.Column, "Year");
                pivot.AddFieldToArea(PivotFieldType.Data, "Amount");

                // Initial refresh
                pivot.PivotCache.Refresh();

                // -------------------------------------------------
                // 6. Append more rows to the source data (A6:C8)
                // -------------------------------------------------
                string[] moreFruits = { "Fig", "Grape", "Honeydew" };
                int[] moreYears = { 2021, 2021, 2021 };
                int[] moreAmounts = { 100, 110, 120 };

                for (int i = 0; i < moreFruits.Length; i++)
                {
                    int row = i + 6; // Continue after the original 5 rows
                    dataSheet.Cells[row, 0].Value = moreFruits[i];
                    dataSheet.Cells[row, 1].Value = moreYears[i];
                    dataSheet.Cells[row, 2].Value = moreAmounts[i];
                }

                // -------------------------------------------------
                // 7. Expand the PivotTable source range to include new rows
                // -------------------------------------------------
                // Use the overload that accepts an array of source ranges
                string[] newSources = new string[]
                {
                    "DataSheet!A1:C8",
                    "AdditionalSheet!A1:C3",
                    "ThirdSheet!A1:C3"
                };
                pivot.ChangeDataSource(newSources);
                pivot.PivotCache.Refresh();

                // -------------------------------------------------
                // 8. Create UnionRanges on all three worksheets
                // -------------------------------------------------
                UnionRange unionRangeSheet1 = workbook.Worksheets.CreateUnionRange("A1:C8", 0);
                UnionRange unionRangeSheet2 = workbook.Worksheets.CreateUnionRange("A1:C3", 1);
                UnionRange unionRangeSheet3 = workbook.Worksheets.CreateUnionRange("A1:C3", 2);

                // Combine the three UnionRanges into a single UnionRange
                UnionRange combinedUnion = unionRangeSheet1.Union(unionRangeSheet2).Union(unionRangeSheet3);
                combinedUnion.Value = "CombinedRange";

                // Apply a style to highlight the combined range
                Style highlightStyle = workbook.CreateStyle();
                highlightStyle.Font.Color = Color.Blue;
                highlightStyle.Font.IsBold = true;
                highlightStyle.Pattern = BackgroundType.Solid;
                highlightStyle.ForegroundColor = Color.LightYellow;

                combinedUnion.ApplyStyle(highlightStyle, new StyleFlag { All = true });

                // -------------------------------------------------
                // 9. Save the workbook
                // -------------------------------------------------
                string outputPath = "UnionRangePivotDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}