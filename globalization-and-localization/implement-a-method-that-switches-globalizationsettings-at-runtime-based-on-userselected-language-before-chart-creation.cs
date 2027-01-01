// Title: Switch Aspose.Cells ChartGlobalizationSettings at runtime using a user‑selected language in C#
// Common Searches: how to change chart globalization settings at runtime in Aspose.Cells C# | apply user selected language to Excel chart titles with Aspose.Cells | dynamic localization of chart axis titles using Aspose.Cells .NET | create custom ChartGlobalizationSettings based on ISO language code | save workbook with language specific chart filename Aspose.Cells
// Tags: runtime chart globalization settings Aspose.Cells | custom ChartGlobalizationSettings C# implementation | localized chart titles and axes Aspose.Cells | dynamic language selection for Excel charts | save localized chart workbook Xlsx Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace GlobalizationSwitchDemo
{
    // Custom globalization settings that provide localized strings for charts
    // The example prompts the user for a two‑letter ISO language code, builds a workbook with sample data, adds a column chart, and creates a custom ChartGlobalizationSettings object that returns localized strings for the chart title, axis titles, and series name. These strings are applied to the chart before saving the workbook as an XLSX file whose name reflects the chosen language.
    public class CustomChartGlobalizationSettings : ChartGlobalizationSettings
    {
        private readonly string _language;

        public CustomChartGlobalizationSettings(string language)
        {
            _language = language?.Trim().ToLowerInvariant() ?? "en";
        }

        public override string GetChartTitleName()
        {
            return _language switch
            {
                "fr" => "Titre du graphique",
                "de" => "Diagrammtitel",
                "es" => "Título del gráfico",
                _ => "Chart Title"
            };
        }

        public override string GetAxisTitleName()
        {
            return _language switch
            {
                "fr" => "Titre de l'axe",
                "de" => "Achsentitel",
                "es" => "Título del eje",
                _ => "Axis Title"
            };
        }

        public override string GetSeriesName()
        {
            return _language switch
            {
                "fr" => "Série",
                "de" => "Serie",
                "es" => "Serie",
                _ => "Series"
            };
        }

        public override string GetOtherName()
        {
            return _language switch
            {
                "fr" => "Autre",
                "de" => "Andere",
                "es" => "Otro",
                _ => "Other"
            };
        }
    }

    class Program
    {
        /// <param name="languageCode">Two‑letter ISO language code (e.g., "en", "fr", "de", "es").</param>
        /// <returns>Instance of ChartGlobalizationSettings with localized strings.</returns>
        private static ChartGlobalizationSettings CreateGlobalizationSettings(string languageCode)
        {
            if (string.IsNullOrWhiteSpace(languageCode))
                languageCode = "en";

            return new CustomChartGlobalizationSettings(languageCode);
        }

        static void Main(string[] args)
        {
            try
            {
                // Prompt user for language selection
                Console.WriteLine("Select language for chart globalization:");
                Console.WriteLine("  en – English (default)");
                Console.WriteLine("  fr – French");
                Console.WriteLine("  de – German");
                Console.WriteLine("  es – Spanish");
                Console.Write("Enter language code: ");
                string userLang = Console.ReadLine();

                if (string.IsNullOrWhiteSpace(userLang))
                    userLang = "en";

                // Create a new workbook and populate sample data
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                cells["A1"].PutValue("Category");
                cells["A2"].PutValue("A");
                cells["A3"].PutValue("B");
                cells["A4"].PutValue("C");

                cells["B1"].PutValue("Value");
                cells["B2"].PutValue(10);
                cells["B3"].PutValue(20);
                cells["B4"].PutValue(30);

                // Add a column chart
                int chartIndex = sheet.Charts.Add(ChartType.Column, 6, 0, 20, 15);
                Chart chart = sheet.Charts[chartIndex];

                // Set data source
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";

                // Create localization settings
                ChartGlobalizationSettings gSettings = CreateGlobalizationSettings(userLang);

                // Apply localized strings to the chart
                chart.Title.Text = gSettings.GetChartTitleName();
                chart.ValueAxis.Title.Text = gSettings.GetAxisTitleName();
                chart.CategoryAxis.Title.Text = gSettings.GetAxisTitleName();

                // Optionally set series name (used in legend)
                chart.NSeries[0].Name = gSettings.GetSeriesName();

                // Save the workbook with a name that reflects the chosen language
                string outputFile = $"Chart_{userLang}.xlsx";
                workbook.Save(outputFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully as \"{outputFile}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
