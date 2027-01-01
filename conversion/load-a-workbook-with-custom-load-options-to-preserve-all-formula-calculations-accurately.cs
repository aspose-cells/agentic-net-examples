// Title: Load an Excel workbook with custom LoadOptions to retain formulas and calculation chain in Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells load workbook with LoadOptions without losing formulas | How to keep the calculation chain when loading an XLSX file using Aspose.Cells | Using LoadOptions to preserve formula evaluation in Aspose.Cells .NET | Aspose.Cells load Excel file with full workbook data including formulas | Enable full formula recalculation after loading workbook with Aspose.Cells
// Tags: LoadOptions full workbook load Aspose.Cells | Enable calculation chain setting Aspose.Cells | MemorySetting.MemoryPreference usage Aspose.Cells | Retain formula calculations Aspose.Cells | C# workbook load with custom options Aspose.Cells | Preserve Excel formula integrity Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsLoadWithCustomOptions
{
    // The example demonstrates creating a LoadOptions object for XLSX files, configuring MemorySetting, loading the workbook with these options, enabling the calculation chain, optionally recalculating formulas, and saving the workbook. This ensures that all formulas, styles, and calculation settings are retained throughout the load‑save process.
    class Program
    {
        static void Main(string[] args)
        {
            const string inputPath = "input.xlsx";
            const string outputPath = "output_preserved.xlsx";

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // 1. Create LoadOptions that keep the full workbook (formulas, styles, etc.).
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx)
                {
                    // LoadDataOnly is not required; default is false (full load).
                    MemorySetting = MemorySetting.MemoryPreference
                };

                // 2. Load the workbook with the custom options.
                Workbook workbook = new Workbook(inputPath, loadOptions);

                // 3. Ensure the calculation chain is preserved.
                workbook.Settings.FormulaSettings.EnableCalculationChain = true;

                // Optional: force full recalculation to verify formulas.
                workbook.CalculateFormula();

                // 4. Demonstrate that formulas are intact.
                Worksheet firstSheet = workbook.Worksheets[0];
                Console.WriteLine("First worksheet name: " + firstSheet.Name);

                int printed = 0;
                foreach (Cell cell in firstSheet.Cells)
                {
                    if (printed >= 5) break;

                    string address = cell.Name;
                    string formula = cell.IsFormula ? cell.Formula : "(no formula)";
                    string value = cell.Value?.ToString() ?? "(null)";

                    Console.WriteLine($"{address}: Formula = {formula}, Value = {value}");
                    printed++;
                }

                // 5. Save the workbook to confirm the load/save cycle retains formulas.
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook successfully saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An exception occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
