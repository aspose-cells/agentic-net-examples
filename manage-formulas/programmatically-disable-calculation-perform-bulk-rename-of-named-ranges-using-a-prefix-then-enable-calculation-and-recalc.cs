using System;
using System.IO;
using System.Linq;
using Aspose.Cells;

namespace BulkRenameNamedRanges
{
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: BulkRenameNamedRanges <input.xlsx> <output.xlsx> [prefix]");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];
            string prefix = args.Length >= 3 ? args[2] : "New_";

            // Ensure the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" not found.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // -------------------------------------------------
                // 1. (Optional) Disable automatic calculation
                // -------------------------------------------------
                // In newer Aspose.Cells versions the CalcMode property may be unavailable.
                // If it exists, set it to Manual; otherwise, continue without disabling.
                try
                {
                    // Attempt to set calculation mode to Manual via reflection (covers both old and new APIs)
                    var settings = workbook.Settings;
                    var calcModeProp = settings.GetType().GetProperty("CalcMode");
                    if (calcModeProp != null)
                    {
                        var calcModeEnum = Type.GetType("Aspose.Cells.CalculationMode, Aspose.Cells");
                        var manualValue = Enum.Parse(calcModeEnum, "Manual");
                        calcModeProp.SetValue(settings, manualValue);
                        Console.WriteLine("Calculation mode set to Manual (disabled).");
                    }
                    else
                    {
                        Console.WriteLine("CalcMode property not available; proceeding without disabling calculation.");
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to change calculation mode: {ex.Message}");
                }

                // -------------------------------------------------
                // 2. Bulk rename all defined names (named ranges)
                // -------------------------------------------------
                int renameCount = 0;
                foreach (Name definedName in workbook.Worksheets.Names)
                {
                    try
                    {
                        string originalName = definedName.Text;
                        string newName = prefix + originalName;
                        int suffix = 1;

                        // Ensure the new name is unique
                        while (workbook.Worksheets.Names.Any(n => n.Text.Equals(newName, StringComparison.OrdinalIgnoreCase)))
                        {
                            newName = $"{prefix}{originalName}_{suffix}";
                            suffix++;
                        }

                        definedName.Text = newName;
                        renameCount++;
                        Console.WriteLine($"Renamed \"{originalName}\" -> \"{newName}\"");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Error renaming a name: {ex.Message}");
                    }
                }

                Console.WriteLine($"Total named ranges renamed: {renameCount}");

                // -------------------------------------------------
                // 3. Re‑enable automatic calculation and recalculate
                // -------------------------------------------------
                try
                {
                    var settings = workbook.Settings;
                    var calcModeProp = settings.GetType().GetProperty("CalcMode");
                    if (calcModeProp != null)
                    {
                        var calcModeEnum = Type.GetType("Aspose.Cells.CalculationMode, Aspose.Cells");
                        var autoValue = Enum.Parse(calcModeEnum, "Automatic");
                        calcModeProp.SetValue(settings, autoValue);
                        Console.WriteLine("Calculation mode set back to Automatic.");
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to restore calculation mode: {ex.Message}");
                }

                // Force a full recalculation of all formulas.
                workbook.CalculateFormula();
                Console.WriteLine("Workbook formulas recalculated.");

                // -------------------------------------------------
                // 4. Save the modified workbook
                // -------------------------------------------------
                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}