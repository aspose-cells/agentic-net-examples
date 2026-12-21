// Title: How to apply custom SettableGlobalizationSettings to an Aspose.Cells workbook before adding subtotals for localized total labels (C#)
// Common Searches: C# Aspose.Cells set custom total label for subtotals using SettableGlobalizationSettings | localize subtotal total name in Excel workbook with Aspose.Cells .NET | apply globalization settings before Cells.Subtotal to get Russian "Итого" label | Aspose.Cells example for customizing subtotal labels in different languages | change sum total name in Aspose.Cells subtotals programmatically
// Tags: SettableGlobalizationSettings subtotal label localization | Aspose.Cells workbook globalization before subtotal | C# customize subtotal total name Excel | localized total label Russian Aspose.Cells | Cells.Subtotal with custom globalization settings

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsGlobalizationDemo
{
    // The sample creates a new workbook, fills it with category and amount data, configures a SettableGlobalizationSettings object to replace the default sum total label with the Russian word “Итого”, assigns these settings to the workbook, adds subtotals using Cells.Subtotal, prints the resulting rows, and saves the file as Workbook_With_Localized_Subtotals.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            const string outputPath = "Workbook_With_Localized_Subtotals.xlsx";

            // 1. Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // 2. Populate sample data (Category, Amount)
            cells["A1"].PutValue("Category");
            cells["B1"].PutValue("Amount");

            string[] categories = { "Apples", "Bananas", "Oranges", "Apples", "Bananas", "Oranges" };
            double[] amounts = { 120, 80, 150, 130, 90, 160 };

            for (int i = 0; i < categories.Length; i++)
            {
                cells[i + 2, 0].PutValue(categories[i]);   // Column A
                cells[i + 2, 1].PutValue(amounts[i]);     // Column B
            }

            // 3. Set custom globalization settings for subtotals (Russian label for totals)
            SettableGlobalizationSettings globalization = new SettableGlobalizationSettings();
            globalization.SetTotalName(ConsolidationFunction.Sum, "Итого");
            workbook.Settings.GlobalizationSettings = globalization; // Apply before adding subtotals

            // 4. Add subtotals using the CellArea overload
            try
            {
                // Define the data range (including header)
                CellArea area = CellArea.CreateCellArea("A1", $"B{categories.Length + 1}");

                // Group by column 0 (Category) and subtotal column 1 (Amount)
                // replace = true, pageBreaks = false, summaryBelow = true
                cells.Subtotal(area, 0, ConsolidationFunction.Sum, new int[] { 1 }, true, false, true);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error while adding subtotals: {ex.Message}");
                return;
            }

            // 5. Display worksheet content after adding localized subtotals
            Console.WriteLine("Worksheet content after adding localized subtotals:");
            int lastRow = sheet.Cells.MaxDataRow;
            for (int row = 0; row <= lastRow; row++)
            {
                string category = sheet.Cells[row, 0].StringValue;
                string amount = sheet.Cells[row, 1].StringValue;
                Console.WriteLine($"Row {row + 1}: Category = \"{category}\", Amount = \"{amount}\"");
            }

            // 6. Save the workbook
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
    }
}
