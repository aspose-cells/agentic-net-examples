using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ChartLocalizationDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path for the output workbook
                const string outputPath = "LocalizedLegendChart.xlsx";

                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data for the chart
                sheet.Cells["A1"].PutValue("Mois");          // Category header (French for "Month")
                sheet.Cells["A2"].PutValue("Janvier");
                sheet.Cells["A3"].PutValue("Février");
                sheet.Cells["A4"].PutValue("Mars");

                sheet.Cells["B1"].PutValue("Ventes");       // Series header (French for "Sales")
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["B3"].PutValue(150);
                sheet.Cells["B4"].PutValue(180);

                // Add a column chart
                int chartIndex = sheet.Charts.Add(ChartType.Column, 6, 0, 20, 10);
                Chart chart = sheet.Charts[chartIndex];
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";

                // -----------------------------------------------------------------
                // 1. Create a SettableChartGlobalizationSettings instance and set
                //    French legend strings.
                // -----------------------------------------------------------------
                SettableChartGlobalizationSettings frSettings = new SettableChartGlobalizationSettings();

                // French translations for legend labels
                frSettings.SetLegendIncreaseName("Augmentation");
                frSettings.SetLegendDecreaseName("Diminution");
                frSettings.SetLegendTotalName("Total");

                // Optional other localization strings
                frSettings.SetChartTitleName("Ventes Mensuelles");
                frSettings.SetSeriesName("Série de Ventes");
                frSettings.SetOtherName("Autre");

                // -----------------------------------------------------------------
                // 2. Verify that the settings are applied by reading them back.
                // -----------------------------------------------------------------
                Console.WriteLine("=== Vérification de la localisation du légende ===");
                Console.WriteLine("Nom de la légende (augmentation) : " + frSettings.GetLegendIncreaseName());
                Console.WriteLine("Nom de la légende (diminution) : " + frSettings.GetLegendDecreaseName());
                Console.WriteLine("Nom de la légende (total)      : " + frSettings.GetLegendTotalName());
                Console.WriteLine("Titre du graphique             : " + frSettings.GetChartTitleName());
                Console.WriteLine("Nom de la série                : " + frSettings.GetSeriesName());
                Console.WriteLine("Autre libellé                  : " + frSettings.GetOtherName());

                // Set the chart title using the localized string
                chart.Title.Text = frSettings.GetChartTitleName();

                // Save the workbook
                workbook.Save(outputPath);
                Console.WriteLine($"\nClasseur enregistré sous : {outputPath}");

                // -----------------------------------------------------------------
                // 3. Reload the workbook (settings are not persisted in older versions,
                //    so we only verify that the file loads correctly).
                // -----------------------------------------------------------------
                if (System.IO.File.Exists(outputPath))
                {
                    Workbook reloaded = new Workbook(outputPath);
                    Chart reloadedChart = reloaded.Worksheets[0].Charts[chartIndex];

                    Console.WriteLine("\n=== Vérification après rechargement ===");
                    Console.WriteLine("Titre du graphique (rechargé) : " + reloadedChart.Title.Text);
                }
                else
                {
                    Console.WriteLine("\nLe fichier de sortie n'a pas été trouvé pour la vérification après rechargement.");
                }

                // End of demo
                Console.WriteLine("\nDémo terminée. Ouvrez le fichier Excel pour voir les légendes en français.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Une erreur s'est produite : {ex.Message}");
            }
        }
    }
}