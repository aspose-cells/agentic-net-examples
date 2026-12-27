using System;
using System.Globalization;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // 1. Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // 2. Apply globalization – set the workbook culture to French (France)
            // This influences how dates, numbers, etc., are interpreted.
            workbook.Settings.CultureInfo = new CultureInfo("fr-FR");

            // 3. Populate data with French column headers and sample rows
            // Header row (row 0)
            sheet.Cells["A1"].PutValue("Produit");      // Product
            sheet.Cells["B1"].PutValue("Catégorie");    // Category

            // Data rows
            sheet.Cells["A2"].PutValue("Ordinateur portable"); // Laptop
            sheet.Cells["B2"].PutValue("Électronique");        // Electronics

            sheet.Cells["A3"].PutValue("Chemise");             // Shirt
            sheet.Cells["B3"].PutValue("Vêtements");          // Clothing

            sheet.Cells["A4"].PutValue("Téléphone");          // Phone
            sheet.Cells["B4"].PutValue("Électronique");        // Electronics

            sheet.Cells["A5"].PutValue("Pantalon");           // Pants
            sheet.Cells["B5"].PutValue("Vêtements");          // Clothing

            // 4. Apply an AutoFilter to the range A1:B5
            sheet.AutoFilter.Range = "A1:B5";

            // 5. Filter the second column (index 1) for the French term "Électronique"
            sheet.AutoFilter.Filter(1, "Électronique");

            // 6. Refresh the filter to ensure rows are hidden/shown correctly
            sheet.AutoFilter.Refresh();

            // 7. Verify that only rows with "Électronique" are visible
            bool testPassed = true;
            // Rows 1‑4 correspond to Excel rows 2‑5 (zero‑based index)
            for (int row = 1; row <= 4; row++)
            {
                // Use the Row object's IsHidden property to check visibility
                bool isHidden = sheet.Cells.Rows[row].IsHidden;
                string category = sheet.Cells[row, 1].StringValue; // column B (index 1)

                if (category == "Électronique")
                {
                    if (isHidden)
                    {
                        Console.WriteLine($"FAIL: Row {row + 1} (Électronique) is hidden.");
                        testPassed = false;
                    }
                }
                else
                {
                    if (!isHidden)
                    {
                        Console.WriteLine($"FAIL: Row {row + 1} (\"{category}\") is visible but should be hidden.");
                        testPassed = false;
                    }
                }
            }

            // 8. Output test result
            Console.WriteLine(testPassed
                ? "SUCCESS: AutoFilter correctly handled localized column headers."
                : "ERROR: AutoFilter did not behave as expected with localized headers.");

            // 9. Save the workbook for manual inspection
            string outFile = "AutoFilterLocalizedDemo.xlsx";
            workbook.Save(outFile, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to \"{outFile}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Exception occurred: {ex.Message}");
        }
    }
}