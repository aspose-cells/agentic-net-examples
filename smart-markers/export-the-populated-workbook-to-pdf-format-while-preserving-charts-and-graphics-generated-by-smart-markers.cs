// Title: Export an Excel workbook with smart markers and charts to PDF using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells export smart marker populated workbook to PDF with chart preservation | How to keep Excel charts when converting to PDF with Aspose.Cells in .NET | Aspose.Cells PdfSaveOptions example for chart rendering in C# | Saving a smart marker generated Excel file as PDF/A-1b using Aspose.Cells | Export Excel to PDF one page per sheet while retaining charts in C#
// Tags: smart markers to PDF conversion Aspose.Cells | preserve Excel charts in PDF export C# | PdfSaveOptions chart rendering Aspose.Cells | PDF/A-1b compliance Aspose.Cells C# | one page per sheet PDF save Aspose.Cells

using System;
using System.Data;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;

// The example loads an Excel template containing smart markers, fills it with product data via WorkbookDesigner, adds a column chart referencing the populated range, configures PdfSaveOptions (including one page per sheet and PDF/A‑1b compliance), and saves the workbook as a PDF while preserving all chart graphics.
class Program
{
    static void Main()
    {
        try
        {
            // Define file paths
            string templatePath = "SmartMarkerTemplate.xlsx";
            string outputPdfPath = "Result.pdf";

            // Verify that the template file exists
            if (!File.Exists(templatePath))
                throw new FileNotFoundException($"Template file not found: {templatePath}");

            // Load the workbook that contains smart markers
            Workbook workbook = new Workbook(templatePath);

            // ------------------------------------------------------------
            // Prepare data source for smart markers
            // ------------------------------------------------------------
            DataTable productTable = new DataTable("Products");
            productTable.Columns.Add("Name", typeof(string));
            productTable.Columns.Add("Quantity", typeof(int));
            productTable.Columns.Add("Price", typeof(double));

            productTable.Rows.Add("Apple", 30, 1.20);
            productTable.Rows.Add("Banana", 45, 0.80);
            productTable.Rows.Add("Orange", 20, 1.50);

            // ------------------------------------------------------------
            // Process smart markers using WorkbookDesigner
            // ------------------------------------------------------------
            WorkbookDesigner designer = new WorkbookDesigner(workbook);
            // Set named data source (name first, then the DataTable)
            designer.SetDataSource("Products", productTable);
            designer.Process();

            // ------------------------------------------------------------
            // Add a chart that references the populated data
            // ------------------------------------------------------------
            Worksheet sheet = workbook.Worksheets[0];

            // Add a column chart positioned below the data region
            int chartIndex = sheet.Charts.Add(ChartType.Column, 10, 0, 25, 10);
            Chart chart = sheet.Charts[chartIndex];
            chart.Title.Text = "Product Sales";

            // Data range: B2:C4 (Quantity and Price columns)
            chart.NSeries.Add("B2:C4", true);
            chart.NSeries[0].Name = "Quantity";
            chart.NSeries[1].Name = "Price";

            // Category axis labels from column A (product names)
            chart.NSeries.CategoryData = "A2:A4";

            // ------------------------------------------------------------
            // Configure PDF save options to preserve charts and graphics
            // ------------------------------------------------------------
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                OnePagePerSheet = true,               // Optional: one PDF page per worksheet
                Compliance = PdfCompliance.PdfA1b      // Optional: PDF/A-1b compliance
            };

            // ------------------------------------------------------------
            // Save the workbook as PDF
            // ------------------------------------------------------------
            workbook.Save(outputPdfPath, pdfOptions);

            Console.WriteLine($"Workbook successfully exported to PDF: {outputPdfPath}");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("An error occurred during PDF export:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}
