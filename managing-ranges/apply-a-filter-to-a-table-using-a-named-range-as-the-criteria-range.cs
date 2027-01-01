// Title: Apply an Advanced Filter to an Aspose.Cells ListObject using a named range as criteria in C#
// Common Searches: C# Aspose.Cells filter a ListObject using a named range for criteria | How to use Worksheet.AdvancedFilter with a named range in Aspose.Cells | Apply advanced filter to an Excel table programmatically with Aspose.Cells C# | Aspose.Cells example filtering rows by category using named range criteria | Using a named range as the criteria range for AdvancedFilter in Aspose.Cells C#
// Tags: advanced filter named range Aspose.Cells C# | filter ListObject with criteria range Aspose.Cells | Aspose.Cells worksheet advanced filter example | C# filter Excel table using named range | apply advanced filter to table Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Tables; // For ListObject

// The example creates a workbook, defines a ListObject (table) with product data, sets up a named range containing the filter header and value, and then calls Worksheet.AdvancedFilter to filter the table in place based on that named range. Visible rows are printed and the filtered workbook is saved as an XLSX file.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "Data";

            // ---------- Populate sample data ----------
            // Headers
            sheet.Cells["A1"].PutValue("Product");
            sheet.Cells["B1"].PutValue("Category");
            sheet.Cells["C1"].PutValue("Price");

            // Data rows
            sheet.Cells["A2"].PutValue("Apple");
            sheet.Cells["B2"].PutValue("Fruits");
            sheet.Cells["C2"].PutValue(2.5);

            sheet.Cells["A3"].PutValue("Carrot");
            sheet.Cells["B3"].PutValue("Vegetables");
            sheet.Cells["C3"].PutValue(1.2);

            sheet.Cells["A4"].PutValue("Banana");
            sheet.Cells["B4"].PutValue("Fruits");
            sheet.Cells["C4"].PutValue(1.8);

            sheet.Cells["A5"].PutValue("Broccoli");
            sheet.Cells["B5"].PutValue("Vegetables");
            sheet.Cells["C5"].PutValue(2.0);

            // ---------- Define a table (ListObject) ----------
            int tableIndex = sheet.ListObjects.Add(0, 0, 4, 2, true);
            ListObject table = sheet.ListObjects[tableIndex];
            table.DisplayName = "ProductsTable";

            // ---------- Create criteria range ----------
            // Header must match the column header in the table
            sheet.Cells["E1"].PutValue("Category");
            sheet.Cells["E2"].PutValue("Fruits");

            // Define a named range that refers to the criteria cells (E1:E2)
            int nameIndex = workbook.Worksheets.Names.Add("MyCriteria");
            Name criteriaName = workbook.Worksheets.Names[nameIndex];
            criteriaName.RefersTo = "=Data!$E$1:$E$2";

            // ---------- Apply Advanced Filter ----------
            // Filter in place, list range includes headers, criteria range is the named range
            sheet.AdvancedFilter(
                false,                 // filter in place
                "A1:C5",               // list range (the table)
                "MyCriteria",          // criteria range (named range)
                null,                  // copy to (null because we filter in place)
                false);                // do not restrict to unique records

            // ---------- Output filtered rows ----------
            Console.WriteLine("Filtered rows (Category = Fruits):");
            int lastRow = sheet.Cells.MaxDataRow;
            for (int row = 1; row <= lastRow; row++) // start from 1 to skip header
            {
                // Rows hidden by the filter have IsHidden = true
                if (sheet.Cells.Rows[row].IsHidden)
                    continue;

                string product = sheet.Cells[row, 0].StringValue;
                string category = sheet.Cells[row, 1].StringValue;
                double price = sheet.Cells[row, 2].DoubleValue;

                Console.WriteLine($"{product}\t{category}\t{price}");
            }

            // ---------- Save workbook ----------
            string outFile = "FilteredTableUsingNamedRange.xlsx";
            workbook.Save(outFile, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to \"{outFile}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
