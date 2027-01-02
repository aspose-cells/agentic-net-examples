using System;
using System.Collections.Generic;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace ImportCustomObjectsDemo
{
    // Simple POCO representing a product
    public class Product
    {
        public string Name { get; set; } = string.Empty;
        // Description may contain HTML tags (e.g., <b> for bold)
        public string Description { get; set; } = string.Empty;
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Prepare sample data with HTML bold tags in the description.
                // -----------------------------------------------------------------
                List<Product> products = new List<Product>
                {
                    new Product { Name = "Apple",  Description = "<b>Fresh</b> and juicy" },
                    new Product { Name = "Banana", Description = "Rich in <b>potassium</b>" },
                    new Product { Name = "Carrot", Description = "Good source of <b>beta‑carotene</b>" }
                };

                // Convert the list to an object array as required by ImportCustomObjects.
                object[] productArray = products.ToArray();

                // -----------------------------------------------------------------
                // 2. Create a new workbook and get the first worksheet.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // -----------------------------------------------------------------
                // 3. Configure ImportTableOptions (HTML tags are preserved by default).
                // -----------------------------------------------------------------
                ImportTableOptions importOptions = new ImportTableOptions();

                // -----------------------------------------------------------------
                // 4. Import the custom objects starting at cell A1 (row 0, column 0).
                // -----------------------------------------------------------------
                // The first column will contain the property "Name",
                // the second column will contain "Description".
                sheet.Cells.ImportCustomObjects(productArray, 0, 0, importOptions);

                // -----------------------------------------------------------------
                // 5. Save the workbook as XLSX and also as HTML to verify
                //    that the bold tags are retained in the HTML output.
                // -----------------------------------------------------------------
                string xlsxPath = "Products.xlsx";
                string htmlPath = "Products.html";

                workbook.Save(xlsxPath, SaveFormat.Xlsx);
                workbook.Save(htmlPath, SaveFormat.Html);

                Console.WriteLine("Workbook saved successfully:");
                Console.WriteLine($"- Excel file: {xlsxPath}");
                Console.WriteLine($"- HTML file (check bold tags): {htmlPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while importing custom objects:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}