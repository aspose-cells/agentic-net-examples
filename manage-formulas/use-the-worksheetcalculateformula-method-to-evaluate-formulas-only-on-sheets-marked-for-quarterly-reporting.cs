// Title: Calculate formulas only on worksheets marked as Quarterly using Worksheet.CalculateFormula in Aspose.Cells for .NET
// Common Searches: how to use Worksheet.CalculateFormula to evaluate formulas on selected worksheets in Aspose.Cells C# | filter worksheets by custom property before calculating formulas with Aspose.Cells .NET | calculate Excel formulas only on sheets flagged as Quarterly using Aspose.Cells API | Aspose.Cells C# example for conditional formula calculation based on worksheet custom properties | run formula calculation on specific worksheets in a workbook with Aspose.Cells
// Tags: Worksheet.CalculateFormula conditional evaluation | Aspose.Cells custom property worksheet filtering | C# selective formula calculation Excel workbook | quarterly report sheet formula processing Aspose | Aspose.Cells calculation options per worksheet

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Properties;

namespace QuarterlyFormulaEvaluator
{
    // The example loads or creates an Excel workbook, adds a custom property "ReportType" with the value "Quarterly" to designate reporting sheets, then iterates through all worksheets, checks each sheet's custom properties, and invokes Worksheet.CalculateFormula with CalculationOptions only on the quarterly‑marked sheets before saving the workbook.
    class Program
    {
        static void Main(string[] args)
        {
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            try
            {
                Workbook workbook;

                // Load existing workbook if it exists; otherwise create a new one.
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    workbook = new Workbook();
                    // Optionally add a default sheet with some data.
                    workbook.Worksheets[0].Name = "Sheet1";
                }

                // OPTIONAL: Demonstrate how a worksheet can be marked for quarterly reporting.
                // In a real scenario the workbook would already contain this marker.
                MarkQuarterlySheets(workbook);

                // Options for formula calculation.
                CalculationOptions calcOptions = new CalculationOptions();

                // Iterate through all worksheets.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    bool isQuarterly = false;

                    // Check custom properties for the "ReportType" marker.
                    if (sheet.CustomProperties != null && sheet.CustomProperties.Count > 0)
                    {
                        foreach (CustomProperty prop in sheet.CustomProperties)
                        {
                            if (string.Equals(prop.Name, "ReportType", StringComparison.OrdinalIgnoreCase) &&
                                string.Equals(prop.Value, "Quarterly", StringComparison.OrdinalIgnoreCase))
                            {
                                isQuarterly = true;
                                break;
                            }
                        }
                    }

                    if (isQuarterly)
                    {
                        Console.WriteLine($"Calculating formulas on quarterly sheet: {sheet.Name}");

                        // Calculate formulas only on this worksheet.
                        // The second parameter indicates whether to calculate recursively.
                        sheet.CalculateFormula(calcOptions, true);
                    }
                    else
                    {
                        Console.WriteLine($"Skipping sheet: {sheet.Name}");
                    }
                }

                // Save the workbook with calculated values.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during processing:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <param name="workbook">The workbook to modify.</param>
        private static void MarkQuarterlySheets(Workbook workbook)
        {
            // Example: Mark the first sheet as quarterly, second as annual.
            if (workbook.Worksheets.Count > 0)
            {
                Worksheet quarterlySheet = workbook.Worksheets[0];
                quarterlySheet.Name = "Q1_Report";
                quarterlySheet.CustomProperties.Add("ReportType", "Quarterly");
            }

            if (workbook.Worksheets.Count > 1)
            {
                Worksheet annualSheet = workbook.Worksheets[1];
                annualSheet.Name = "Annual_Summary";
                annualSheet.CustomProperties.Add("ReportType", "Annual");
            }

            // Add a simple formula to demonstrate calculation.
            Worksheet demoSheet = workbook.Worksheets[0];
            demoSheet.Cells["A1"].PutValue(10);
            demoSheet.Cells["A2"].PutValue(20);
            demoSheet.Cells["A3"].Formula = "=SUM(A1:A2)"; // Should become 30 after calculation.
        }
    }
}
