using System;
using System.Globalization;
using System.Reflection;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Settings;

namespace PivotTableLocalizationDemo
{
    // Custom globalization settings for pivot tables.
    // Overrides the subtotal label to return a localized string.
    public class FrenchPivotGlobalizationSettings : PivotGlobalizationSettings
    {
        // French translations for the most common subtotal types.
        public override string GetTextOfSubTotal(PivotFieldSubtotalType subTotalType)
        {
            switch (subTotalType)
            {
                case PivotFieldSubtotalType.Sum:
                    return "Somme";
                case PivotFieldSubtotalType.Count:
                    return "Nombre";
                case PivotFieldSubtotalType.Average:
                    return "Moyenne";
                case PivotFieldSubtotalType.Max:
                    return "Maximum";
                case PivotFieldSubtotalType.Min:
                    return "Minimum";
                case PivotFieldSubtotalType.Product:
                    return "Produit";
                case PivotFieldSubtotalType.Var:
                    return "Variance";
                default:
                    // Fallback to the base implementation for any types we haven't translated.
                    return base.GetTextOfSubTotal(subTotalType);
            }
        }

        // Optionally translate other UI strings (e.g., Grand Total, Row Labels, etc.).
        public override string GetTextOfGrandTotal()
        {
            return "Total général";
        }

        public override string GetTextOfRowLabels()
        {
            return "Étiquettes de ligne";
        }

        public override string GetTextOfColumnLabels()
        {
            return "Étiquettes de colonne";
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a workbook and fill it with sample data.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Header row
                cells["A1"].PutValue("Produit");
                cells["B1"].PutValue("Catégorie");
                cells["C1"].PutValue("Quantité");
                cells["D1"].PutValue("Prix");

                // Sample data
                string[,] data = new string[,]
                {
                    { "Pomme", "Fruit", "120", "0.5" },
                    { "Banane", "Fruit", "80", "0.3" },
                    { "Carotte", "Légume", "150", "0.2" },
                    { "Tomate", "Légume", "100", "0.4" },
                    { "Poire", "Fruit", "60", "0.6" }
                };

                for (int i = 0; i < data.GetLength(0); i++)
                {
                    for (int j = 0; j < data.GetLength(1); j++)
                    {
                        cells[i + 1, j].PutValue(data[i, j]);
                    }
                }

                // -----------------------------------------------------------------
                // 2. Add a pivot table based on the data range.
                // -----------------------------------------------------------------
                // Destination top‑left cell for the pivot table: G3 (row index 2, column index 6)
                PivotTableCreateOptions options = new PivotTableCreateOptions();
                PivotTable pivotTable = sheet.PivotTables.Add("A1:D6", 2, 6, options);

                // Row field: Produit
                pivotTable.AddFieldToArea(PivotFieldType.Row, 0);
                // Column field: Catégorie
                pivotTable.AddFieldToArea(PivotFieldType.Column, 1);
                // Data field: Quantité (Sum)
                pivotTable.AddFieldToArea(PivotFieldType.Data, 2);
                // Data field: Prix (Average)
                pivotTable.AddFieldToArea(PivotFieldType.Data, 3);
                // Enable subtotals for the row field
                pivotTable.RowFields[0].Subtotals = PivotFieldSubtotalType.Sum |
                                                    PivotFieldSubtotalType.Count |
                                                    PivotFieldSubtotalType.Average;

                // -----------------------------------------------------------------
                // 3. Apply custom pivot table globalization settings.
                // -----------------------------------------------------------------
                // Set the workbook's culture to French (France) – this influences
                // number/date formatting.
                workbook.Settings.CultureInfo = new CultureInfo("fr-FR");

                // Assign the custom pivot globalization settings using reflection
                // to stay compatible with different Aspose.Cells versions.
                try
                {
                    PropertyInfo pivotSettingsProp = workbook.Settings.GetType()
                        .GetProperty("PivotTableSettings", BindingFlags.Public | BindingFlags.Instance);
                    if (pivotSettingsProp != null)
                    {
                        object pivotSettings = pivotSettingsProp.GetValue(workbook.Settings);
                        PropertyInfo globalizationProp = pivotSettings?.GetType()
                            .GetProperty("PivotGlobalizationSettings", BindingFlags.Public | BindingFlags.Instance);
                        if (globalizationProp != null)
                        {
                            FrenchPivotGlobalizationSettings frenchSettings = new FrenchPivotGlobalizationSettings();
                            globalizationProp.SetValue(pivotSettings, frenchSettings);
                        }
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine("Failed to set custom pivot globalization settings: " + ex.Message);
                }

                // -----------------------------------------------------------------
                // 4. Save the workbook.
                // -----------------------------------------------------------------
                string outputPath = "LocalizedPivotTable.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
                Console.WriteLine("Open the file in Excel with French language settings to see localized subtotal labels.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}