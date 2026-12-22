using Aspose.Cells;
using System;

/// <summary>
/// Represents a product with an ID, name, and HTML‑enabled description.
/// </summary>
public class Product
{
    public int Id { get; set; }
    public string Name { get; set; } = string.Empty;
    public string Description { get; set; } = string.Empty;
}

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook.
            Workbook workbook = new Workbook();

            // Access the first worksheet.
            Worksheet sheet = workbook.Worksheets[0];

            // Sample data containing HTML tags in the Description field.
            Product[] products = new Product[]
            {
                new Product { Id = 1, Name = "Apple",  Description = "<b>Fresh</b> red apple" },
                new Product { Id = 2, Name = "Banana", Description = "<b>Ripe</b> yellow banana" },
                new Product { Id = 3, Name = "Cherry", Description = "<b>Sweet</b> dark cherry" }
            };

            // Import the custom objects starting at cell A1 (row 0, column 0).
            // The HTML tags will be stored as plain text in the cells.
            sheet.Cells.ImportCustomObjects(products, 0, 0, new ImportTableOptions());

            // Save the workbook to a file.
            workbook.Save("ProductsWithHtml.xlsx");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}