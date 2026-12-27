// Title: How to disable changing the default save format for a protected workbook in Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# prevent user from changing the save format of a protected workbook | set DisableSaveFormat property via reflection in Aspose.Cells workbook settings | save a password‑protected workbook as XLSX without allowing format change using Aspose.Cells | C# Aspose.Cells lock default save format after Workbook.Protect | using reflection to modify Aspose.Cells Settings.DisableSaveFormat flag
// Tags: protect workbook structure Aspose.Cells | disable save format Aspose.Cells | reflection set workbook settings property C# | save protected workbook as XLSX Aspose.Cells | Workbook.Protect with DisableSaveFormat example

using System;
using System.IO;
using System.Reflection;
using Aspose.Cells;

// The example creates a workbook, adds data, protects its structure and windows with a password, uses reflection to enable the Settings.DisableSaveFormat flag when available, ensures the output folder exists, and saves the protected workbook as an XLSX file while preventing format changes.
class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a new workbook and add some sample data.
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "Demo";
            sheet.Cells["A1"].PutValue("Workbook protection demo");
            sheet.Cells["A2"].PutValue(DateTime.Now);

            // -----------------------------------------------------------------
            // 2. Protect the workbook (structure + windows) with a password.
            // -----------------------------------------------------------------
            workbook.Protect(ProtectionType.All, "StrongPassword123");

            // -----------------------------------------------------------------
            // 3. Attempt to disable changing the default file format when saving.
            //    This property may not exist in all versions; ignore if unavailable.
            // -----------------------------------------------------------------
            try
            {
                // Use reflection to set the property only if it exists.
                PropertyInfo prop = workbook.Settings.GetType().GetProperty("DisableSaveFormat",
                    BindingFlags.Public | BindingFlags.Instance);
                if (prop != null && prop.CanWrite)
                {
                    prop.SetValue(workbook.Settings, true);
                }
            }
            catch (Exception ex)
            {
                // Log but continue if reflection fails.
                Console.WriteLine($"Unable to set DisableSaveFormat: {ex.Message}");
            }

            // -----------------------------------------------------------------
            // 4. Save the workbook in the default XLSX format.
            // -----------------------------------------------------------------
            string outPath = "ProtectedWorkbook.xlsx";

            // Ensure the directory exists before saving.
            string outDir = Path.GetDirectoryName(Path.GetFullPath(outPath));
            if (!Directory.Exists(outDir))
            {
                Directory.CreateDirectory(outDir);
            }

            workbook.Save(outPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
