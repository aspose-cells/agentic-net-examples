// Title: Embedding product images into Excel cells using Aspose.Cells smart markers and a byte[] data source (C#)
// Common Searches: C# Aspose.Cells smart marker to insert images from byte array | How to bind a List of objects with image byte[] to Excel using smart markers | Insert product photos into Excel worksheet with Aspose.Cells WorkbookDesigner | Process a specific range of smart markers that include images in Aspose.Cells | Use custom object source for image smart markers in Aspose.Cells C#
// Tags: Aspose.Cells smart markers image binding | C# embed image byte array into Excel cell | WorkbookDesigner process range with images | Excel cell image from custom object source | populate Excel with product photos using Aspose.Cells

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace EmbedImageSmartMarkers
{
    // Custom data class that holds a name and binary image data
    // The example creates a List<Product> where each Product contains a name and a photo as a byte[]. It places text and image smart markers (&=$Name, &=$Photo) in a worksheet, binds the list to the WorkbookDesigner as "Products", processes the markers within a named range, and saves the workbook as an XLSX file with the images embedded in the cells.
    public class Product
    {
        public string Name { get; set; }

        // The image data must be a byte[] (e.g., PNG, JPEG, BMP)
        public byte[] Photo { get; set; }

        public Product(string name, byte[] photo)
        {
            Name = name;
            Photo = photo;
        }
    }

    class Program
    {
        static void Main()
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Prepare the data source (list of Product objects)
                // -----------------------------------------------------------------
                string imagePath1 = "logo1.png"; // ensure this file exists next to the exe
                string imagePath2 = "logo2.jpg"; // ensure this file exists next to the exe

                if (!File.Exists(imagePath1) || !File.Exists(imagePath2))
                {
                    Console.WriteLine("Image files not found. Please place 'logo1.png' and 'logo2.jpg' in the executable directory.");
                    return;
                }

                byte[] imgBytes1 = File.ReadAllBytes(imagePath1);
                byte[] imgBytes2 = File.ReadAllBytes(imagePath2);

                List<Product> products = new List<Product>
                {
                    new Product("Aspose", imgBytes1),
                    new Product("Contoso", imgBytes2)
                };

                // -----------------------------------------------------------------
                // 2. Create a workbook and place smart markers for text and image
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Header row
                cells["A1"].PutValue("Product Name");
                cells["B1"].PutValue("Product Image");

                // Row 2 and onward will be filled by the smart marker processor
                // Text marker for Name: &=$Name
                // Image marker for Photo: &=$Photo
                cells["A2"].PutValue("&=$Name");
                cells["B2"].PutValue("&=$Photo");

                // -----------------------------------------------------------------
                // 3. Bind the data source to the workbook designer
                // -----------------------------------------------------------------
                WorkbookDesigner designer = new WorkbookDesigner(workbook);
                // Bind the list to a variable name "Products"
                designer.SetDataSource("Products", products);

                // Define the range that contains the smart markers.
                // Use fully qualified Aspose.Cells.Range to avoid ambiguity with System.Range.
                Aspose.Cells.Range markerRange = sheet.Cells.CreateRange("A2:B2");
                markerRange.Name = "_CellsSmartMarkers";

                // Process only the defined range (preserve other content)
                designer.Process(markerRange, true);

                // -----------------------------------------------------------------
                // 4. Save the result
                // -----------------------------------------------------------------
                string outputPath = "ProductsWithImages.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
