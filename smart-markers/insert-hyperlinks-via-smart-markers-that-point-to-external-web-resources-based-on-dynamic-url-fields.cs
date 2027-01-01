// Title: Create clickable hyperlinks in Excel using Aspose.Cells smart markers with C#
// Common Searches: Aspose.Cells C# add hyperlink to cell after smart marker processing | how to convert URL text to clickable link in Excel using WorkbookDesigner | C# generate Excel report with smart markers and hyperlink column | populate hyperlink column from DataTable using Aspose.Cells smart markers | add cell‑level hyperlink in Aspose.Cells after processing smart markers
// Tags: smart markers hyperlink insertion C# | Aspose.Cells WorkbookDesigner URL hyperlink | Excel cell hyperlink from DataTable Aspose | C# generate clickable links with Aspose.Cells | hyperlink creation using Aspose.Cells API

using System;
using System.Data;
using System.IO;
using Aspose.Cells;

// The example builds an Excel workbook with smart markers for Name and Url columns, fills a DataTable with names and URLs, processes the markers via WorkbookDesigner, then iterates over the resulting URL cells to replace plain text with clickable hyperlinks using the sheet.Hyperlinks.Add method, and finally saves the file as an XLSX workbook.
class Program
{
    static void Main()
    {
        try
        {
            // 1. Create a new workbook and get the first worksheet.
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "Report";

            // 2. Build a simple template that uses smart markers.
            // Header row
            sheet.Cells["A1"].PutValue("Name");
            sheet.Cells["B1"].PutValue("Website");

            // Smart marker rows (starting at row 2, zero‑based index 1)
            // & = indicates a smart marker. The column names must match the DataTable fields.
            sheet.Cells["A2"].PutValue("&=Name");
            sheet.Cells["B2"].PutValue("&=Url");

            // 3. Prepare the dynamic data source (DataTable) with URLs.
            DataTable dt = new DataTable("Links");
            dt.Columns.Add("Name", typeof(string));
            dt.Columns.Add("Url", typeof(string));

            dt.Rows.Add("Aspose", "https://www.aspose.com");
            dt.Rows.Add("GitHub", "https://github.com");
            dt.Rows.Add("Stack Overflow", "https://stackoverflow.com");

            // 4. Use WorkbookDesigner to process the smart markers.
            WorkbookDesigner designer = new WorkbookDesigner(workbook);
            designer.SetDataSource(dt);
            designer.Process();

            // 5. After processing, convert the plain URL text in column B into actual hyperlinks.
            int startRow = 1; // zero‑based index for the first data row
            int totalRows = dt.Rows.Count;

            for (int i = 0; i < totalRows; i++)
            {
                int rowIndex = startRow + i;
                Cell urlCell = sheet.Cells[rowIndex, 1]; // column B (index 1)

                string url = urlCell.StringValue?.Trim();
                if (!string.IsNullOrEmpty(url))
                {
                    // Ensure the cell displays the URL text.
                    urlCell.PutValue(url);

                    try
                    {
                        // Add a hyperlink that covers only this cell.
                        sheet.Hyperlinks.Add(rowIndex, 1, rowIndex, 1, url);
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Failed to add hyperlink at R{rowIndex + 1}C2: {ex.Message}");
                    }
                }
            }

            // 6. Save the resulting workbook.
            string outputPath = "SmartMarkerHyperlinks.xlsx";

            // Ensure the directory exists before saving.
            string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
            if (!Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
