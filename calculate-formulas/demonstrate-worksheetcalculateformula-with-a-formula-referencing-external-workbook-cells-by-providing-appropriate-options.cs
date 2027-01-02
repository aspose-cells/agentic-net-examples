using System;
using System.IO;
using Aspose.Cells;

namespace WorksheetCalculateFormulaExternalDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // Step 1: Create an external workbook that will be referenced.
            // -----------------------------------------------------------------
            string externalFile = "External.xlsx";

            try
            {
                // Create a new workbook for external data
                Workbook externalWb = new Workbook();
                Worksheet externalWs = externalWb.Worksheets[0];
                externalWs.Name = "DataSheet";

                // Put a sample value in cell A1
                externalWs.Cells["A1"].PutValue(123.45);

                // Save the external workbook to disk
                externalWb.Save(externalFile, SaveFormat.Xlsx);
                externalWb.Dispose();
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error creating external workbook: {ex.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // Step 2: Create the main workbook that contains a formula
            //         referencing the external workbook.
            // -----------------------------------------------------------------
            Workbook mainWb = new Workbook();
            Worksheet mainWs = mainWb.Worksheets[0];
            mainWs.Name = "MainSheet";

            // Register the external link (optional but clarifies the source)
            try
            {
                if (File.Exists(externalFile))
                {
                    mainWb.Worksheets.ExternalLinks.Add(externalFile, new[] { "DataSheet!A1" });
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error adding external link: {ex.Message}");
                // Continue; the formula may still resolve if the file exists.
            }

            // Put a label in B1
            mainWs.Cells["B1"].PutValue("Result of external reference * 2");

            // Formula that references the external workbook's A1 cell
            // Note: The external file name must be enclosed in square brackets.
            string externalFormula = $"='[{externalFile}]DataSheet'!A1*2";
            mainWs.Cells["B2"].Formula = externalFormula;

            // -----------------------------------------------------------------
            // Step 3: Configure CalculationOptions (ignore errors if desired).
            // -----------------------------------------------------------------
            CalculationOptions calcOptions = new CalculationOptions
            {
                // For demonstration we do NOT ignore errors so that missing links are reported.
                // Set to true to hide such errors.
                IgnoreError = false
            };

            // -----------------------------------------------------------------
            // Step 4: Calculate formulas using the configured options.
            // -----------------------------------------------------------------
            try
            {
                // Ensure the external file exists before calculation
                if (!File.Exists(externalFile))
                {
                    Console.WriteLine($"External file '{externalFile}' not found.");
                    return;
                }

                mainWb.CalculateFormula(calcOptions);
                Console.WriteLine("Formula calculation completed successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during formula calculation: {ex.Message}");
            }

            // -----------------------------------------------------------------
            // Step 5: Retrieve and display the calculated result.
            // -----------------------------------------------------------------
            Cell resultCell = mainWs.Cells["B2"];
            Console.WriteLine($"Formula in B2: {resultCell.Formula}");
            Console.WriteLine($"Calculated value in B2: {resultCell.Value}");

            // -----------------------------------------------------------------
            // Step 6: Save the main workbook to verify the result in Excel.
            // -----------------------------------------------------------------
            string mainFile = "MainWithExternalReference.xlsx";
            try
            {
                mainWb.Save(mainFile, SaveFormat.Xlsx);
                Console.WriteLine($"Main workbook saved as '{mainFile}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving main workbook: {ex.Message}");
            }

            // Clean up
            mainWb.Dispose();

            // Keep console window open when run from IDE
            Console.WriteLine("Press any key to exit...");
            Console.ReadKey();
        }
    }
}