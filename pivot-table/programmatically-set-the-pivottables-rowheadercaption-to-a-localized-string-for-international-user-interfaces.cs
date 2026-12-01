// Title: Setting a localized Row Header caption on an Aspose.Cells PivotTable in C#
// Common Searches: C# Aspose.Cells set pivot table row header caption based on culture | localize pivot table UI text with PivotGlobalizationSettings in .NET | change 'Row Labels' caption in Aspose.Cells pivot to Spanish | programmatically translate pivot table row labels using CultureInfo Aspose.Cells | Aspose.Cells example for customizing pivot table row header for multilingual workbook
// Tags: Aspose.Cells pivot row header caption localization | PivotGlobalizationSettings custom row labels | C# set pivot row header text | multilingual pivot table Aspose.Cells | CultureInfo pivot UI translation

using System;
using System.Globalization;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Settings;

namespace PivotRowHeaderCaptionDemo
{
    // The example creates a workbook, adds sample sales data, builds a pivot table, and then uses PivotGlobalizationSettings together with the current UI CultureInfo to assign a translated string to the pivot's RowHeaderCaption (e.g., Spanish, French, German). After refreshing and calculating the pivot, the workbook is saved as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and add sample data
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet dataSheet = workbook.Worksheets[0];
                dataSheet.Name = "Data";

                // Populate sample data
                // Header row
                dataSheet.Cells["A1"].PutValue("Country");
                dataSheet.Cells["B1"].PutValue("Year");
                dataSheet.Cells["C1"].PutValue("Sales");

                // Data rows
                string[,] sample = new string[,]
                {
                    { "USA", "2020", "1500" },
                    { "USA", "2021", "1700" },
                    { "Germany", "2020", "1200" },
                    { "Germany", "2021", "1300" },
                    { "Japan", "2020", "1100" },
                    { "Japan", "2021", "1150" }
                };

                for (int i = 0; i < sample.GetLength(0); i++)
                {
                    dataSheet.Cells[i + 1, 0].PutValue(sample[i, 0]); // Country
                    dataSheet.Cells[i + 1, 1].PutValue(sample[i, 1]); // Year
                    dataSheet.Cells[i + 1, 2].PutValue(sample[i, 2]); // Sales
                }

                // -----------------------------------------------------------------
                // 2. Add a worksheet that will host the pivot table
                // -----------------------------------------------------------------
                Worksheet pivotSheet = workbook.Worksheets.Add("Pivot");

                // -----------------------------------------------------------------
                // 3. Create the pivot table
                // -----------------------------------------------------------------
                // Source range: Data!A1:C7
                // Destination top‑left cell: A3 in the pivot sheet
                int pivotIndex = pivotSheet.PivotTables.Add(
                    "=Data!A1:C7",   // source data range
                    "A3",            // destination cell
                    "SalesPivot");   // pivot table name

                PivotTable pivot = pivotSheet.PivotTables[pivotIndex];

                // Add fields to the pivot table
                pivot.AddFieldToArea(PivotFieldType.Row, "Country");
                pivot.AddFieldToArea(PivotFieldType.Column, "Year");
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

                // -----------------------------------------------------------------
                // 4. Localize the Row Header Caption
                // -----------------------------------------------------------------
                // Create a PivotGlobalizationSettings instance. This class provides
                // localized strings for various UI elements of a pivot table.
                PivotGlobalizationSettings globalization = new PivotGlobalizationSettings();

                // Example: Use the current UI culture to obtain the appropriate text.
                // If the library does not automatically adapt to CultureInfo, you can
                // manually select a language. Here we demonstrate Spanish (es‑ES).
                CultureInfo uiCulture = CultureInfo.CurrentUICulture;
                Console.WriteLine($"Current UI Culture: {uiCulture.Name}");

                // For demonstration, force Spanish if the current culture is not Spanish.
                if (!uiCulture.Name.StartsWith("es", StringComparison.OrdinalIgnoreCase))
                {
                    uiCulture = new CultureInfo("es-ES");
                    Console.WriteLine("Switching to Spanish (es-ES) for demonstration.");
                }

                // Aspose.Cells does not expose a direct method to change the language of
                // PivotGlobalizationSettings, but you can retrieve the generic "Row Labels"
                // text and then replace it with a custom translation.
                // Get the default English text for "Row Labels"
                string defaultRowLabel = globalization.GetTextOfRowLabels(); // e.g., "Row Labels"

                // Provide a simple translation dictionary (in a real scenario you would
                // use resource files or a localization framework).
                string localizedRowHeader;
                switch (uiCulture.Name)
                {
                    case "es-ES":
                        localizedRowHeader = "Etiquetas de fila"; // Spanish translation
                        break;
                    case "fr-FR":
                        localizedRowHeader = "Étiquettes de ligne"; // French translation
                        break;
                    case "de-DE":
                        localizedRowHeader = "Zeilenbeschriftungen"; // German translation
                        break;
                    default:
                        // Fallback to the default text if no translation is defined
                        localizedRowHeader = defaultRowLabel;
                        break;
                }

                // Assign the localized caption to the pivot table
                pivot.RowHeaderCaption = localizedRowHeader;
                Console.WriteLine($"RowHeaderCaption set to: \"{pivot.RowHeaderCaption}\"");

                // -----------------------------------------------------------------
                // 5. Refresh and calculate the pivot table
                // -----------------------------------------------------------------
                pivot.RefreshData();
                pivot.CalculateData();

                // -----------------------------------------------------------------
                // 6. Save the workbook
                // -----------------------------------------------------------------
                string outputPath = "PivotTable_RowHeaderCaption_Localized.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\"");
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
