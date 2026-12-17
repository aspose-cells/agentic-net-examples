// Title: Add an external CSS stylesheet to Aspose.Cells‑generated HTML and style tables with TableCssId prefix using C#
// Common Searches: C# how to link an external CSS file to HTML produced by Aspose.Cells | Programmatically add a <link> tag to Aspose.Cells HTML output | Apply CSS styles to Aspose.Cells tables using the TableCssId selector | Use HtmlSaveOptions to save workbook as HTML and then attach a stylesheet | Create and reference an external stylesheet for Aspose.Cells generated tables in C#
// Tags: Aspose.Cells HtmlSaveOptions external stylesheet | C# modify generated HTML to reference CSS | TableCssId CSS selector for Aspose.Cells tables | site‑wide styling for Aspose.Cells HTML tables | generate CSS file for Aspose.Cells workbook output

using System;
using System.IO;
using Aspose.Cells;

// The example creates a workbook, saves it as a single HTML file with Aspose.Cells, then inserts a <link> tag for an external CSS file before the closing </head>. It also generates a stylesheet that targets tables whose id starts with 'TableCssId', applying border, header, cell padding, and alternating row colors for consistent site‑wide appearance.
class Program
{
    static void Main(string[] args)
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a sample workbook with some data
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Header row
            cells["A1"].PutValue("Product");
            cells["B1"].PutValue("Category");
            cells["C1"].PutValue("Price");

            // Sample data
            cells["A2"].PutValue("Apple");
            cells["B2"].PutValue("Fruit");
            cells["C2"].PutValue(1.20);

            cells["A3"].PutValue("Carrot");
            cells["B3"].PutValue("Vegetable");
            cells["C3"].PutValue(0.80);

            cells["A4"].PutValue("Bread");
            cells["B4"].PutValue("Bakery");
            cells["C4"].PutValue(2.50);

            // -----------------------------------------------------------------
            // 2. Configure HTML save options
            // -----------------------------------------------------------------
            HtmlSaveOptions htmlOptions = new HtmlSaveOptions
            {
                // Export the whole workbook as a single HTML file
                ExportWorksheetCSSSeparately = false,

                // Optional: make the HTML more presentation‑friendly
                PresentationPreference = true
            };

            // -----------------------------------------------------------------
            // 3. Save the workbook to HTML
            // -----------------------------------------------------------------
            string htmlFilePath = "output.html";
            workbook.Save(htmlFilePath, htmlOptions);
            Console.WriteLine($"Workbook saved as HTML to '{htmlFilePath}'.");

            // -----------------------------------------------------------------
            // 4. Insert a link to an external stylesheet into the generated HTML
            // -----------------------------------------------------------------
            string cssFileName = "styles.css";
            string cssLinkTag = $"<link rel=\"stylesheet\" type=\"text/css\" href=\"{cssFileName}\" />";

            if (File.Exists(htmlFilePath))
            {
                string htmlContent = File.ReadAllText(htmlFilePath);
                int headCloseIndex = htmlContent.IndexOf("</head>", StringComparison.OrdinalIgnoreCase);
                if (headCloseIndex >= 0)
                {
                    htmlContent = htmlContent.Insert(headCloseIndex, cssLinkTag + Environment.NewLine);
                    File.WriteAllText(htmlFilePath, htmlContent);
                    Console.WriteLine("External stylesheet link inserted into HTML.");
                }
                else
                {
                    Console.WriteLine("Warning: </head> tag not found. Stylesheet link not inserted.");
                }
            }
            else
            {
                Console.WriteLine($"Error: HTML file '{htmlFilePath}' not found.");
            }

            // -----------------------------------------------------------------
            // 5. Create the external stylesheet that targets the generated tables
            // -----------------------------------------------------------------
            string cssContent = @"
/* Site‑wide styling for Aspose.Cells generated tables */
table[id^='TableCssId'] {
    border-collapse: collapse;
    width: 100%;
    margin-bottom: 20px;
}

/* Header row styling */
table[id^='TableCssId'] th {
    background-color: #4CAF50;
    color: white;
    padding: 8px;
    text-align: left;
}

/* Data cell styling */
table[id^='TableCssId'] td {
    border: 1px solid #ddd;
    padding: 8px;
}

/* Alternate row coloring */
table[id^='TableCssId'] tr:nth-child(even) {
    background-color: #f2f2f2;
}
";
            try
            {
                File.WriteAllText(cssFileName, cssContent);
                Console.WriteLine($"External stylesheet '{cssFileName}' created.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to create stylesheet '{cssFileName}': {ex.Message}");
            }

            Console.WriteLine("Process completed successfully.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
