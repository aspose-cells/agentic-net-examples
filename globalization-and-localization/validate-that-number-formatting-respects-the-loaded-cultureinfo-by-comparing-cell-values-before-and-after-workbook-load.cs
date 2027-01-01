// Title: Validate that number formatting follows the loaded CultureInfo by comparing cell StringValue before and after saving an XLSX workbook with Aspose.Cells for .NET
// Common Searches: how to check that Aspose.Cells preserves French number format after reloading an XLSX file | Aspose.Cells .NET compare cell formatted string before and after workbook save | verify CultureInfo persistence in a saved Excel workbook using Aspose.Cells | C# ensure number format consistency when loading a workbook with different regional settings | Aspose.Cells validate custom number style remains unchanged after file round‑trip
// Tags: Aspose.Cells CultureInfo persistence verification | French locale custom numeric style | Excel workbook round‑trip formatting consistency | Cell formatted string equality after reload | Enforce region settings on workbook load

using System;
using System.Globalization;
using System.IO;
using Aspose.Cells;

// The example creates an XLSX workbook, sets the region to France and the runtime CultureInfo to fr-FR, applies a custom numeric style, captures the cell's formatted string, saves the file, reloads it, restores the CultureInfo if necessary, retrieves the formatted string again, and confirms that both strings match, proving that number formatting respects the loaded CultureInfo. The temporary file is then deleted.
class Program
{
    static void Main(string[] args)
    {
        // Temporary workbook path
        string filePath = Path.Combine(Path.GetTempPath(), "CultureInfoValidation.xlsx");
        string formattedBeforeSave = null; // will hold the formatted string before saving

        try
        {
            // ---------- Create workbook with French culture ----------
            using (Workbook wb = new Workbook())
            {
                // Set region (persisted) and culture (runtime)
                wb.Settings.Region = CountryCode.France;
                wb.Settings.CultureInfo = new CultureInfo("fr-FR");

                // Create a style with a culture‑dependent number format
                Style style = wb.CreateStyle();
                style.Custom = "#,##0.00";

                // Apply style to a cell and put a numeric value
                Worksheet sheet = wb.Worksheets[0];
                Cell cell = sheet.Cells["A1"];
                cell.PutValue(1234567.89);
                cell.SetStyle(style);

                // Capture formatted string before saving
                formattedBeforeSave = cell.StringValue;
                Console.WriteLine($"Formatted before save (culture {wb.Settings.CultureInfo.Name}): '{formattedBeforeSave}'");

                // Save workbook
                wb.Save(filePath, SaveFormat.Xlsx);
            }

            // Ensure the file exists before loading
            if (!File.Exists(filePath))
            {
                Console.WriteLine("ERROR: Workbook file was not created.");
                Environment.Exit(1);
            }

            // ---------- Load workbook and enforce culture ----------
            using (Workbook loadedWb = new Workbook(filePath))
            {
                // If CultureInfo is not persisted, restore it from Region
                if (loadedWb.Settings.CultureInfo == null || loadedWb.Settings.CultureInfo.Name != "fr-FR")
                {
                    loadedWb.Settings.CultureInfo = new CultureInfo("fr-FR");
                }

                // Access the same cell
                Worksheet loadedSheet = loadedWb.Worksheets[0];
                Cell loadedCell = loadedSheet.Cells["A1"];
                string formattedAfterLoad = loadedCell.StringValue;
                Console.WriteLine($"Formatted after load (culture {loadedWb.Settings.CultureInfo.Name}): '{formattedAfterLoad}'");

                // ---------- Validation ----------
                if (formattedBeforeSave == formattedAfterLoad)
                {
                    Console.WriteLine("SUCCESS: Number formatting respects the loaded CultureInfo.");
                }
                else
                {
                    Console.WriteLine("FAILURE: Formatted values differ before and after load.");
                    Console.WriteLine($"Before: '{formattedBeforeSave}'");
                    Console.WriteLine($"After : '{formattedAfterLoad}'");
                    Environment.Exit(1);
                }
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Unexpected error: {ex.Message}");
            Environment.Exit(1);
        }
        finally
        {
            // Clean up temporary file (ignore any deletion errors)
            try
            {
                if (File.Exists(filePath))
                {
                    File.Delete(filePath);
                }
            }
            catch
            {
                // Suppress any exceptions during cleanup
            }
        }
    }
}
