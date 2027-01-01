// Title: Apply German (de-DE) locale to named‑range formulas and save with German function names using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set workbook culture to de-DE for German Excel functions | Create a named range and use SUM formula that is saved as SUMME with Aspose.Cells | Check if a German Excel language pack is installed via Windows registry in C# | Save an Excel workbook with German function names using Aspose.Cells .NET API | Calculate formulas after changing thread culture to German in Aspose.Cells
// Tags: set workbook culture de-DE Aspose.Cells | named range formula localization .NET | save workbook with German Excel functions | registry detection German Excel language pack C# | calculate formulas after culture change Aspose.Cells

using System;
using System.Globalization;
using System.IO;
using System.Threading;
using Aspose.Cells;
using Microsoft.Win32;

namespace GermanLocaleNamedRangeDemo
{
    // The example sets the thread and workbook culture to de-DE, creates a workbook with a named range "MeineDaten", inserts a SUM formula that is automatically translated to the German function name "SUMME", calculates the result, saves the file, reloads it to verify the German formula, and optionally checks the Windows registry for a German Excel language pack installation.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // ------------------------------------------------------------
                // 1. Set the current thread to German culture (de-DE)
                // ------------------------------------------------------------
                CultureInfo germanCulture = new CultureInfo("de-DE");
                Thread.CurrentThread.CurrentCulture = germanCulture;
                Thread.CurrentThread.CurrentUICulture = germanCulture;
                Console.WriteLine($"Current thread culture set to: {CultureInfo.CurrentCulture.Name}");

                // ------------------------------------------------------------
                // 2. Create a new workbook and apply German culture to its settings
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                workbook.Settings.CultureInfo = germanCulture;

                // ------------------------------------------------------------
                // 3. Add data to the first worksheet
                // ------------------------------------------------------------
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Daten";

                sheet.Cells["A1"].PutValue(10);
                sheet.Cells["A2"].PutValue(20);
                sheet.Cells["B1"].PutValue(30);
                sheet.Cells["B2"].PutValue(40);

                // ------------------------------------------------------------
                // 4. Define a named range that covers the data area
                // ------------------------------------------------------------
                string namedRange = "MeineDaten";

                // Add the named range (global scope) and set its reference
                int nameIndex = workbook.Worksheets.Names.Add(namedRange);
                Name nameObj = workbook.Worksheets.Names[nameIndex];
                nameObj.RefersTo = $"={sheet.Name}!$A$1:$B$2";
                Console.WriteLine($"Named range \"{namedRange}\" created for {sheet.Name}!A1:B2.");

                // ------------------------------------------------------------
                // 5. Insert a formula that uses the named range
                // ------------------------------------------------------------
                Cell formulaCell = sheet.Cells["C1"];
                formulaCell.Formula = $"SUM({namedRange})";
                Console.WriteLine($"Formula set in C1: {formulaCell.Formula}");

                // ------------------------------------------------------------
                // 6. Calculate the formula
                // ------------------------------------------------------------
                workbook.CalculateFormula();
                Console.WriteLine($"Calculated value in C1: {formulaCell.Value}");

                // ------------------------------------------------------------
                // 7. Save the workbook – the formula will be stored using German function names
                // ------------------------------------------------------------
                string outputPath = Path.Combine(Environment.CurrentDirectory, "GermanLocaleWorkbook.xlsx");
                try
                {
                    workbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Workbook saved to: {outputPath}");
                }
                catch (Exception saveEx)
                {
                    Console.WriteLine($"Error saving workbook: {saveEx.Message}");
                }

                // ------------------------------------------------------------
                // 8. Reload the workbook to verify the translated formula
                // ------------------------------------------------------------
                if (File.Exists(outputPath))
                {
                    try
                    {
                        Workbook reloaded = new Workbook(outputPath);
                        string savedFormula = reloaded.Worksheets[0].Cells["C1"].Formula;
                        Console.WriteLine($"Formula read back from saved file: {savedFormula}");

                        if (!string.IsNullOrEmpty(savedFormula) && savedFormula.Contains("SUMME"))
                        {
                            Console.WriteLine("Success: Formula was translated to German locale.");
                        }
                        else
                        {
                            Console.WriteLine("Warning: Formula translation to German did not occur as expected.");
                        }
                    }
                    catch (Exception loadEx)
                    {
                        Console.WriteLine($"Error loading workbook: {loadEx.Message}");
                    }
                }
                else
                {
                    Console.WriteLine("Error: Saved workbook file not found.");
                }

                // ------------------------------------------------------------
                // 9. (Optional) Verify that a German Excel installation is present.
                // ------------------------------------------------------------
                bool germanExcelInstalled = CheckGermanExcelInstallation();
                Console.WriteLine($"German Excel installation detected: {germanExcelInstalled}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        private static bool CheckGermanExcelInstallation()
        {
            try
            {
                const string baseKey = @"SOFTWARE\Microsoft\Office";
                using (RegistryKey officeRoot = Registry.LocalMachine.OpenSubKey(baseKey))
                {
                    if (officeRoot == null)
                        return false;

                    foreach (string subKeyName in officeRoot.GetSubKeyNames())
                    {
                        // Consider only version subkeys (e.g., "16.0")
                        if (!Version.TryParse(subKeyName, out _))
                            continue;

                        string langPackPath = $@"{subKeyName}\Excel\Addins\LanguagePack";
                        using (RegistryKey langKey = officeRoot.OpenSubKey(langPackPath))
                        {
                            if (langKey == null)
                                continue;

                            // Check for a "Locale" value equal to German LCID (1031)
                            object localeObj = langKey.GetValue("Locale");
                            if (localeObj != null && int.TryParse(localeObj.ToString(), out int locale) && locale == 1031)
                                return true;

                            // Check for subkeys named "de-DE" or "de"
                            foreach (string langSubKey in langKey.GetSubKeyNames())
                            {
                                if (langSubKey.Equals("de-DE", StringComparison.OrdinalIgnoreCase) ||
                                    langSubKey.Equals("de", StringComparison.OrdinalIgnoreCase))
                                {
                                    return true;
                                }
                            }
                        }
                    }
                }
            }
            catch
            {
                // If any exception occurs (e.g., security), assume verification failed.
                return false;
            }

            return false;
        }
    }
}
