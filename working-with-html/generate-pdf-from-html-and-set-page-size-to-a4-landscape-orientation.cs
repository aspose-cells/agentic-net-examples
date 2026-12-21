// Title: Generate PDF from HTML with A4 landscape orientation using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# convert HTML file to PDF with A4 landscape page size | set worksheet page orientation to landscape before PDF export in Aspose.Cells | C# load HTML into Workbook and save as PDF with custom margins using Aspose.Cells | how to apply A4 paper size to all sheets when exporting HTML to PDF with Aspose.Cells | Aspose.Cells PdfSaveOptions one page per sheet vs continuous layout
// Tags: HTML to PDF conversion Aspose.Cells C# | paper size A4 orientation Aspose.Cells | PdfSaveOptions configuration Aspose.Cells | LoadOptions LoadFormat.Html workbook loading | worksheet margin settings inches Aspose.Cells | export workbook as PDF Aspose.Cells | set worksheet page setup Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

// Loads an HTML file into an Aspose.Cells Workbook, configures each worksheet with A4 paper size and landscape orientation (including custom margins), and saves the workbook as a PDF using PdfSaveOptions.
class Program
{
    static void Main()
    {
        // Paths for input HTML and output PDF
        string htmlPath = "input.html";
        string pdfPath = "output.pdf";

        // Ensure the HTML file exists; if not, create a simple sample file.
        if (!File.Exists(htmlPath))
        {
            Console.WriteLine($"HTML file \"{htmlPath}\" not found. Creating a sample HTML file.");
            string sampleHtml = @"
<!DOCTYPE html>
<html>
<head>
    <meta charset='utf-8'>
    <title>Sample HTML for PDF conversion</title>
    <style>
        body { font-family: Arial, Helvetica, sans-serif; margin: 20px; }
        h1 { color: #2E86C1; }
        table { border-collapse: collapse; width: 100%; }
        th, td { border: 1px solid #ddd; padding: 8px; text-align: left; }
        th { background-color: #f2f2f2; }
    </style>
</head>
<body>
    <h1>Sales Report</h1>
    <p>This is a sample HTML document that will be converted to PDF using Aspose.Cells.</p>
    <table>
        <tr><th>Product</th><th>Quantity</th><th>Price</th></tr>
        <tr><td>Apple</td><td>120</td><td>0.50</td></tr>
        <tr><td>Banana</td><td>80</td><td>0.30</td></tr>
        <tr><td>Orange</td><td>150</td><td>0.45</td></tr>
    </table>
</body>
</html>";
            File.WriteAllText(htmlPath, sampleHtml);
            Console.WriteLine($"Sample HTML file created at \"{htmlPath}\".");
        }

        try
        {
            // Load the HTML file into a Workbook.
            // LoadOptions with LoadFormat.Html tells Aspose.Cells to treat the source as HTML.
            LoadOptions loadOptions = new LoadOptions(LoadFormat.Html);
            Workbook workbook = new Workbook(htmlPath, loadOptions);
            Console.WriteLine("HTML file loaded into Workbook successfully.");

            // Configure each worksheet to use A4 paper size and landscape orientation.
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                sheet.PageSetup.PaperSize = PaperSizeType.PaperA4;
                sheet.PageSetup.Orientation = PageOrientationType.Landscape;
                // Optional: set margins if desired (values are in inches)
                sheet.PageSetup.LeftMargin = 0.5;
                sheet.PageSetup.RightMargin = 0.5;
                sheet.PageSetup.TopMargin = 0.5;
                sheet.PageSetup.BottomMargin = 0.5;
            }
            Console.WriteLine("Page setup configured to A4 Landscape for all worksheets.");

            // Create PDF save options. No special options are required for page size/orientation
            // because they are taken from the worksheet's PageSetup.
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                // Example of an additional option: one page per sheet.
                OnePagePerSheet = false
            };

            // Save the workbook as PDF.
            workbook.Save(pdfPath, pdfOptions);
            Console.WriteLine($"PDF generated successfully at \"{pdfPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred during conversion:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}
