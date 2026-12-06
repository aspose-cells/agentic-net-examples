// Title: Assign a custom GlobalizationSettings to each worksheet to display language‑specific SUM subtotal labels in Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells set different subtotal label language for each worksheet | how to apply per‑sheet GlobalizationSettings in Aspose.Cells pivot tables | example of multilingual SUM total name in Aspose.Cells pivot table | assign custom GlobalizationSettings inside a loop for multiple worksheets Aspose.Cells | create pivot tables with localized subtotal names using Aspose.Cells C#
// Tags: custom GlobalizationSettings per worksheet | pivot table subtotal label localization | multilingual SUM total name Aspose.Cells | SetTotalName ConsolidationFunction.Sum C# | loop assign globalization settings workbook

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsGlobalizationDemo
{
    // Custom globalization settings that returns a language‑specific label for the SUM total.
    // You can extend this class to override other methods such as GetSubtotalName if needed.
    // The sample creates a workbook with several worksheets, each populated with identical data. Inside a loop it assigns a CustomGlobalizationSettings instance that defines a language‑specific SUM total label, builds a pivot table on the sheet, refreshes it to apply the custom label, and finally saves the workbook, resulting in per‑sheet multilingual subtotal labels.
    public class CustomGlobalizationSettings : SettableGlobalizationSettings
    {
        private readonly string _sumLabel;

        public CustomGlobalizationSettings(string sumLabel)
        {
            _sumLabel = sumLabel ?? "Total";
            // Set the custom label for the SUM function as a total name.
            // This will also be used for subtotals in pivot tables.
            SetTotalName(ConsolidationFunction.Sum, _sumLabel);
        }

        // Optionally override GetTotalName to ensure the label is returned even if the base
        // implementation is called directly.
        public override string GetTotalName(ConsolidationFunction functionType)
        {
            if (functionType == ConsolidationFunction.Sum)
                return _sumLabel;

            return base.GetTotalName(functionType);
        }
    }

    class Program
    {
        static void Main()
        {
            // Prepare an array of languages (labels) for the SUM subtotal.
            string[] sumLabels = { "Total (EN)", "合計 (JA)", "合计 (ZH)", "Сумма (RU)" };

            // Create a new workbook that will contain several worksheets.
            Workbook workbook = new Workbook();

            // Ensure the workbook has enough worksheets for the demo.
            // The default workbook contains one sheet; we add the rest.
            for (int i = 1; i < sumLabels.Length; i++)
                workbook.Worksheets.Add();

            // Populate each worksheet with identical data and assign a unique
            // GlobalizationSettings instance that uses a different language for the subtotal label.
            for (int i = 0; i < sumLabels.Length; i++)
            {
                Worksheet sheet = workbook.Worksheets[i];
                sheet.Name = $"Sheet_{i + 1}";

                // Fill simple data that will be used in a pivot table.
                Cells cells = sheet.Cells;
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Amount");
                cells["A2"].PutValue("A");
                cells["B2"].PutValue(100);
                cells["A3"].PutValue("B");
                cells["B3"].PutValue(200);
                cells["A4"].PutValue("A");
                cells["B4"].PutValue(150);
                cells["A5"].PutValue("B");
                cells["B5"].PutValue(250);

                // Apply a custom globalization setting to the workbook.
                // Although GlobalizationSettings is a workbook‑level property,
                // we set it inside the loop so that each worksheet gets its own
                // settings before the pivot table that uses them is created.
                workbook.Settings.GlobalizationSettings = new CustomGlobalizationSettings(sumLabels[i]);

                // Create a pivot table that will display the subtotal using the custom label.
                int pivotIndex = sheet.PivotTables.Add("A1:B5", "D1", "PivotTable1");
                PivotTable pivot = sheet.PivotTables[pivotIndex];
                pivot.AddFieldToArea(PivotFieldType.Row, 0);   // Category
                pivot.AddFieldToArea(PivotFieldType.Data, 1);  // Amount
                pivot.DataFields[0].Function = ConsolidationFunction.Sum;

                // Refresh the pivot table to apply the globalization settings.
                pivot.RefreshData();
                pivot.CalculateData();
            }

            // Save the workbook. Each worksheet will show its own subtotal label language.
            string outFile = "Workbook_With_MultiLanguage_Subtotals.xlsx";
            workbook.Save(outFile, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved to '{outFile}'.");
            Console.WriteLine("Each worksheet contains a pivot table with a subtotal label in a different language.");
        }
    }
}
