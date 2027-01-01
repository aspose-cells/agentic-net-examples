// Title: Load an XLSX workbook with French (fr-FR) CultureInfo using Aspose.Cells LoadOptions and preserve thread culture in C#
// Common Searches: Aspose.Cells load XLSX with French locale while keeping original thread culture | C# set CultureInfo on LoadOptions for fr-FR before opening Excel file | How to apply French number formatting to cells after loading workbook in Aspose.Cells | Preserve and restore thread culture when using Aspose.Cells LoadOptions in .NET | Configure workbook.Settings.CultureInfo to French in Aspose.Cells C# example
// Tags: Aspose.Cells LoadOptions French CultureInfo | preserve thread culture Aspose.Cells C# | French numeric custom style Aspose.Cells | Workbook.Settings.CultureInfo fr-FR | load XLSX with locale Aspose.Cells

using System;
using System.Globalization;
using System.IO;
using System.Threading;
using Aspose.Cells;

namespace LoadWorkbookWithFrenchCulture
{
    // The sample checks for the input XLSX file, saves the current thread cultures, switches the thread to French (fr-FR), optionally assigns the French CultureInfo to LoadOptions, loads the workbook, sets Workbook.Settings.CultureInfo to French, creates a custom French number style, applies it to cell A1, recalculates formulas, outputs original and formatted values, saves the workbook, and finally restores the original thread cultures.
    class Program
    {
        static void Main(string[] args)
        {
            const string inputFile = "input.xlsx";
            const string outputFile = "output.xlsx";

            // Verify that the input file exists
            if (!File.Exists(inputFile))
            {
                Console.Error.WriteLine($"Error: The file '{inputFile}' was not found.");
                return;
            }

            // Preserve original thread cultures
            CultureInfo originalCulture = Thread.CurrentThread.CurrentCulture;
            CultureInfo originalUiCulture = Thread.CurrentThread.CurrentUICulture;

            try
            {
                // Set thread culture to French (France)
                CultureInfo frenchCulture = new CultureInfo("fr-FR");
                Thread.CurrentThread.CurrentCulture = frenchCulture;
                Thread.CurrentThread.CurrentUICulture = frenchCulture;

                // Configure LoadOptions with French culture (if supported)
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx);
                // Some Aspose.Cells versions expose CultureInfo on LoadOptions; guard with try/catch
                try
                {
                    loadOptions.CultureInfo = frenchCulture;
                }
                catch { /* Property may not exist in older versions */ }

                // Load workbook
                Workbook workbook = new Workbook(inputFile, loadOptions);

                // Ensure workbook settings also use French culture
                workbook.Settings.CultureInfo = frenchCulture;

                // Access first worksheet and cell A1
                Worksheet sheet = workbook.Worksheets[0];
                Cell cell = sheet.Cells["A1"];
                double numericValue = cell.DoubleValue; // Retrieve numeric value

                // Create a style with French number format
                Style style = workbook.CreateStyle();
                style.Custom = "# ##0,00"; // French format (space as thousand separator, comma as decimal)

                // Display culture‑adjusted format string
                Console.WriteLine($"CultureCustom (should reflect French format): {style.CultureCustom}");

                // Apply style to the cell
                cell.SetStyle(style);

                // Recalculate formulas to update formatted values
                workbook.CalculateFormula();

                // Output values
                Console.WriteLine($"Original numeric value in A1: {numericValue}");
                Console.WriteLine($"Formatted value in A1 (French culture): {cell.StringValue}");

                // Save the workbook
                workbook.Save(outputFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputFile}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"An error occurred: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
            finally
            {
                // Restore original thread cultures
                Thread.CurrentThread.CurrentCulture = originalCulture;
                Thread.CurrentThread.CurrentUICulture = originalUiCulture;
            }
        }
    }
}
