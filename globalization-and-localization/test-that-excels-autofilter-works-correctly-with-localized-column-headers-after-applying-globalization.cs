// Title: Verify Aspose.Cells AutoFilter works with French column headers after setting workbook CultureInfo (C#)
// Common Searches: aspocells filter rows using French column names in C# | apply AutoFilter to a localized Excel worksheet with Aspose.Cells | test visible rows after filtering French category column in Aspose.Cells | set workbook CultureInfo to fr-FR and use AutoFilter in C# | validate Aspose.Cells AutoFilter behavior with non‑default locale
// Tags: Aspose.Cells AutoFilter with CultureInfo | localized Excel headers AutoFilter C# | filter French category column Aspose.Cells | validate visible rows after AutoFilter Aspose.Cells | save workbook as Xlsx after applying AutoFilter

using System;
using System.Globalization;
using Aspose.Cells;

// The example creates a workbook, sets its CultureInfo to French, adds French column headers and data, applies an AutoFilter to range A1:B5, filters the "Catégorie" column for "Électronique", counts non‑hidden rows to confirm only two rows remain visible, and saves the file as AutoFilterLocalizedDemo.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a new workbook and set a non‑default culture (French)
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            workbook.Settings.CultureInfo = new CultureInfo("fr-FR");

            // -----------------------------------------------------------------
            // 2. Populate the worksheet with localized (French) column headers
            // -----------------------------------------------------------------
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Header row (row 0)
            cells["A1"].PutValue("Produit");   // Product
            cells["B1"].PutValue("Catégorie"); // Category

            // Data rows
            cells["A2"].PutValue("Ordinateur portable"); // Laptop
            cells["B2"].PutValue("Électronique");        // Electronics

            cells["A3"].PutValue("Chemise");             // Shirt
            cells["B3"].PutValue("Vêtements");           // Clothing

            cells["A4"].PutValue("Téléphone");           // Phone
            cells["B4"].PutValue("Électronique");        // Electronics

            cells["A5"].PutValue("Pantalon");            // Pants
            cells["B5"].PutValue("Vêtements");           // Clothing

            // -----------------------------------------------------------------
            // 3. Apply an AutoFilter on the range that includes the header row
            // -----------------------------------------------------------------
            sheet.AutoFilter.Range = "A1:B5";

            // -----------------------------------------------------------------
            // 4. Filter the "Catégorie" column (index 1) for the French word "Électronique"
            // -----------------------------------------------------------------
            sheet.AutoFilter.Filter(1, "Électronique");
            sheet.AutoFilter.Refresh();

            // -----------------------------------------------------------------
            // 5. Verify that only rows with "Électronique" are visible.
            // -----------------------------------------------------------------
            int visibleCount = 0;
            for (int row = 1; row <= 4; row++) // rows 2‑5 in Excel (0‑based index)
            {
                // Rows hidden by AutoFilter have IsHidden = true
                if (!sheet.Cells.Rows[row].IsHidden)
                {
                    visibleCount++;
                    Console.WriteLine($"Visible row {row + 1}: {cells[row, 0].StringValue} - {cells[row, 1].StringValue}");
                }
            }

            // Expected visible rows: 2 (Ordinateur portable) and 4 (Téléphone)
            if (visibleCount == 2)
                Console.WriteLine("AutoFilter works correctly with localized column headers.");
            else
                Console.WriteLine($"Unexpected number of visible rows after filtering: {visibleCount}");

            // -----------------------------------------------------------------
            // 6. Save the workbook for manual inspection (optional)
            // -----------------------------------------------------------------
            string outFile = "AutoFilterLocalizedDemo.xlsx";
            workbook.Save(outFile, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outFile}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
