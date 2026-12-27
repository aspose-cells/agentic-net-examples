using System;
using System.Globalization;
using System.IO;
using System.Threading;
using Aspose.Cells;

namespace PreserveThreadCultureDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // 1. Capture the original thread culture (e.g., the culture of the
            //    environment where the application is started).
            // -----------------------------------------------------------------
            CultureInfo originalCulture = Thread.CurrentThread.CurrentCulture;
            Console.WriteLine($"Original thread culture: {originalCulture.Name}");

            // -----------------------------------------------------------------
            // 2. Create a simple workbook, put a numeric value and save it.
            //    This file will be used later to demonstrate loading with a
            //    different culture (French) while keeping the thread culture
            //    unchanged.
            // -----------------------------------------------------------------
            string sampleFile = "SampleData.xlsx";

            // Ensure any previous file is removed to avoid stale data.
            if (File.Exists(sampleFile))
                File.Delete(sampleFile);

            Workbook sourceWorkbook = new Workbook();
            Worksheet sourceSheet = sourceWorkbook.Worksheets[0];
            // Put a number that will be formatted differently in French culture.
            sourceSheet.Cells["A1"].PutValue(1234567.89);
            // Save the workbook.
            sourceWorkbook.Save(sampleFile, SaveFormat.Xlsx);
            Console.WriteLine($"Created sample workbook '{sampleFile}' with value 1234567.89 in cell A1.");

            // -----------------------------------------------------------------
            // 3. Change the current thread culture to French (fr-FR) **only**
            //    for the loading operation. This mimics a scenario where the
            //    file was created in a French locale.
            // -----------------------------------------------------------------
            Thread.CurrentThread.CurrentCulture = new CultureInfo("fr-FR");
            Console.WriteLine($"Thread culture temporarily set to: {Thread.CurrentThread.CurrentCulture.Name}");

            // -----------------------------------------------------------------
            // 4. Load the workbook using LoadOptions. The LoadOptions class does
            //    not expose a CultureInfo property, but Aspose.Cells respects the
            //    thread culture at load time for culture‑dependent features such
            //    as number formatting. By loading while the thread culture is
            //    French, the workbook will adopt French settings internally.
            // -----------------------------------------------------------------
            LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx);
            Workbook loadedWorkbook = null;
            try
            {
                loadedWorkbook = new Workbook(sampleFile, loadOptions);
                Console.WriteLine("Workbook loaded successfully using LoadOptions.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error loading workbook: {ex.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // 5. Immediately restore the original thread culture. This demonstrates
            //    that the loading operation did **not** permanently affect the
            //    thread's culture.
            // -----------------------------------------------------------------
            Thread.CurrentThread.CurrentCulture = originalCulture;
            Console.WriteLine($"Thread culture restored to: {Thread.CurrentThread.CurrentCulture.Name}");

            // -----------------------------------------------------------------
            // 6. Verify that the loaded workbook has French culture settings.
            //    The WorkbookSettings.CultureInfo property reflects the culture
            //    used during loading (it will be null if not explicitly set,
            //    but the formatting will follow the thread culture that was
            //    active at load time). To make the demonstration explicit we
            //    assign the French culture to the workbook settings.
            // -----------------------------------------------------------------
            loadedWorkbook.Settings.CultureInfo = new CultureInfo("fr-FR");
            Console.WriteLine($"Workbook Settings.CultureInfo set to: {loadedWorkbook.Settings.CultureInfo.Name}");

            // -----------------------------------------------------------------
            // 7. Apply a number format that is culture‑dependent and display the
            //    formatted value. In French culture the group separator is a
            //    space and the decimal separator is a comma.
            // -----------------------------------------------------------------
            Worksheet loadedSheet = loadedWorkbook.Worksheets[0];
            Cell targetCell = loadedSheet.Cells["A1"];

            // Create a style with a custom number format.
            Style cultureStyle = loadedWorkbook.CreateStyle();
            cultureStyle.Custom = "#,##0.00"; // Standard numeric format.
            targetCell.SetStyle(cultureStyle);

            // The StringValue reflects the culture‑aware formatting.
            Console.WriteLine($"Formatted cell A1 value (French culture): {targetCell.StringValue}");

            // -----------------------------------------------------------------
            // 8. Save the workbook to a new file to confirm that the culture
            //    information is retained.
            // -----------------------------------------------------------------
            string outputFile = "LoadedWithFrenchCulture.xlsx";
            loadedWorkbook.Save(outputFile, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved as '{outputFile}'.");
            Console.WriteLine("Demo completed successfully.");
        }
    }
}