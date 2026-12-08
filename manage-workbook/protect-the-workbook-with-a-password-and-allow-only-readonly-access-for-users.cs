// Title: Protect an Excel workbook with a password and enable read‑only recommendation using Aspose.Cells for .NET (C#)
// Common Searches: C# code to password protect Excel workbook structure with Aspose.Cells | How to set read‑only recommended flag on an .xlsx file using Aspose.Cells .NET | Aspose.Cells protect workbook and prevent editing in C# | Saving a password‑protected Excel file with Aspose.Cells in C# | Apply workbook protection and read‑only recommendation via reflection Aspose.Cells | Example of protecting workbook structure and marking as read‑only in Aspose.Cells for .NET
// Tags: Workbook.Protect API password Aspose.Cells | IsReadOnlyRecommended property via reflection Aspose.Cells | save password‑protected Xlsx file Aspose.Cells | apply workbook protection C# Aspose.Cells | set read‑only recommendation Excel Aspose.Cells | Aspose.Cells example protecting workbook structure

using System;
using System.IO;
using Aspose.Cells;

namespace WorkbookProtectionDemo
{
    // The sample loads an existing workbook or creates a new one, uses Workbook.Protect to secure the workbook structure with a password, sets the read‑only recommended flag through reflection for SDK compatibility, and saves the result as a password‑protected XLSX file using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // 1. Prepare the source workbook.
            // -----------------------------------------------------------------
            string inputPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "input.xlsx");
            Workbook workbook;

            if (File.Exists(inputPath))
            {
                try
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load \"{inputPath}\": {ex.Message}");
                    Console.WriteLine("Creating a new workbook instead.");
                    workbook = CreateSampleWorkbook();
                }
            }
            else
            {
                workbook = CreateSampleWorkbook();
                Console.WriteLine("No input file found – a sample workbook has been created.");
            }

            // -----------------------------------------------------------------
            // 2. Apply read‑only protection.
            // -----------------------------------------------------------------
            const string password = "MySecretPassword";

            try
            {
                // Protect the workbook structure with a password.
                workbook.Protect(ProtectionType.Structure, password);
                Console.WriteLine("Workbook structure protected with a password.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error protecting workbook: {ex.Message}");
            }

            // Mark the workbook as read‑only recommended (using reflection to stay compatible with older SDK versions).
            try
            {
                var settings = workbook.Settings;
                var prop = settings.GetType().GetProperty("IsReadOnlyRecommended");
                if (prop != null && prop.CanWrite)
                {
                    prop.SetValue(settings, true);
                    Console.WriteLine("Workbook marked as read‑only recommended.");
                }
                else
                {
                    Console.WriteLine("Read‑only recommendation property not available in this SDK version.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error setting read‑only recommendation: {ex.Message}");
            }

            // -----------------------------------------------------------------
            // 3. Save the protected workbook.
            // -----------------------------------------------------------------
            string outputPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "protected_output.xlsx");
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Protected workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save the workbook: {ex.Message}");
            }

            // -----------------------------------------------------------------
            // 4. Clean up.
            // -----------------------------------------------------------------
            workbook.Dispose();
            Console.WriteLine("Demo completed. Press any key to exit.");
            Console.ReadKey();
        }

        /// <returns>A new Workbook instance containing sample data.</returns>
        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            ws.Name = "SampleData";

            // Populate some sample data.
            ws.Cells["A1"].PutValue("Product");
            ws.Cells["B1"].PutValue("Quantity");
            ws.Cells["A2"].PutValue("Apples");
            ws.Cells["B2"].PutValue(120);
            ws.Cells["A3"].PutValue("Bananas");
            ws.Cells["B3"].PutValue(85);
            ws.Cells["A4"].PutValue("Cherries");
            ws.Cells["B4"].PutValue(45);

            // Add a total formula.
            ws.Cells["A5"].PutValue("Total");
            ws.Cells["B5"].Formula = "SUM(B2:B4)";
            wb.CalculateFormula();

            return wb;
        }
    }
}
