// Title: Generate an Excel report of product reviews with variable‑length collections using foreach smart markers in Aspose.Cells for .NET
// Common Searches: Aspose.Cells foreach smart marker example for binding a C# list of objects | how to bind a List<Review> to a smart marker template with WorkbookDesigner | dynamic row creation in an Excel file using Aspose.Cells foreach smart markers | export a collection of product reviews to XLSX using Aspose.Cells smart markers C#
// Tags: foreach smart marker processing with WorkbookDesigner | bind collection to Excel template using Aspose.Cells | dynamic row generation in XLSX via smart markers | export product reviews to Excel C# Aspose | smart marker data source configuration C#

using System;
using System.Collections.Generic;
using Aspose.Cells;

namespace SmartMarkersForeachDemo
{
    // Simple POCO representing a product review
    // The sample defines a Review POCO, creates a List<Review>, builds a template workbook containing smart marker cells (&=Reviews&, &ProductName&, &ReviewText&, &End&) to start and end a foreach loop, binds the list to the "Reviews" data source with WorkbookDesigner, processes the template to expand rows for each review, and saves the generated workbook as ProductReviews_Output.xlsx.
    public class Review
    {
        public string ProductName { get; set; }
        public string ReviewText { get; set; }
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a template workbook that contains Smart Marker syntax
                // -----------------------------------------------------------------
                Workbook templateWorkbook = new Workbook();
                Worksheet sheet = templateWorkbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Header row
                cells["A1"].PutValue("Product");
                cells["B1"].PutValue("Review");

                // Row that starts the foreach loop – the marker "&=Reviews&" tells
                // Aspose.Cells to iterate over the collection named "Reviews".
                cells["A2"].PutValue("&=Reviews&");   // start of loop
                // The cell below will hold the data for each item in the collection.
                cells["A3"].PutValue("&ProductName&"); // field from Review object
                cells["B3"].PutValue("&ReviewText&");  // field from Review object

                // Row that ends the foreach loop – the marker "&End&" terminates it.
                cells["A4"].PutValue("&End&");        // end of loop

                // Adjust column widths for better readability
                sheet.AutoFitColumns();

                // -----------------------------------------------------------------
                // 2. Prepare a variable‑length collection of product reviews
                // -----------------------------------------------------------------
                List<Review> reviews = new List<Review>
                {
                    new Review { ProductName = "Aspose.Cells", ReviewText = "Excellent library for Excel automation." },
                    new Review { ProductName = "Aspose.PDF", ReviewText = "Robust PDF generation features." },
                    new Review { ProductName = "Aspose.Words", ReviewText = "Great for Word document processing." }
                    // You can add as many reviews as needed – the foreach smart marker
                    // will automatically expand the rows to accommodate the collection size.
                };

                // -----------------------------------------------------------------
                // 3. Use WorkbookDesigner to bind the collection and process the template
                // -----------------------------------------------------------------
                WorkbookDesigner designer = new WorkbookDesigner(templateWorkbook);
                designer.SetDataSource("Reviews", reviews);
                designer.Process();

                // -----------------------------------------------------------------
                // 4. Save the resulting workbook
                // -----------------------------------------------------------------
                string outputPath = "ProductReviews_Output.xlsx";

                // Ensure the directory exists (prevents FileNotFoundException on save)
                string outputDir = System.IO.Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !System.IO.Directory.Exists(outputDir))
                {
                    System.IO.Directory.CreateDirectory(outputDir);
                }

                templateWorkbook.Save(outputPath);
                Console.WriteLine($"Workbook generated successfully: {outputPath}");
            }
            catch (Exception ex)
            {
                // Report any runtime errors (e.g., processing errors, I/O issues)
                Console.WriteLine("An error occurred while processing smart markers:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
