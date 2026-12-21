// Title: Import an HTML table into an Excel worksheet as a structured ListObject using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells import HTML table into Excel and convert to ListObject | How to load an HTML file and create a styled table in a .xlsx with Aspose.Cells | Aspose.Cells example for converting HTML table to Excel ListObject with auto‑fit columns | Load HTML content into a workbook and add a structured table using Aspose.Cells .NET | Apply TableStyleMedium9 to an imported HTML table in Excel via Aspose.Cells C#
// Tags: LoadOptions with LoadFormat.Html in Aspose.Cells | Worksheet.ListObjects.Add to create structured table C# | TableStyleType.TableStyleMedium9 application in Aspose.Cells | Workbook.Save using SaveFormat.Xlsx in .NET | MemoryStream HTML content loading for Aspose.Cells workbook

using System;
using System.IO;
using System.Text;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace HtmlTableImportExample
{
    // The sample reads an HTML file, loads it into an Aspose.Cells Workbook via LoadFormat.Html, determines the used cell range, adds a ListObject (structured table) over that range with a custom display name and TableStyleMedium9, auto‑fits the columns, and saves the result as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            const string htmlFilePath = "input.html";
            const string outputFilePath = "ImportedTable.xlsx";

            try
            {
                // Validate input HTML file.
                if (!File.Exists(htmlFilePath))
                {
                    Console.WriteLine($"Error: HTML file \"{htmlFilePath}\" not found.");
                    return;
                }

                // Read HTML content.
                string htmlContent = File.ReadAllText(htmlFilePath);
                byte[] htmlBytes = Encoding.UTF8.GetBytes(htmlContent);

                // Load HTML into a workbook.
                using (MemoryStream stream = new MemoryStream(htmlBytes))
                {
                    LoadOptions loadOptions = new LoadOptions(LoadFormat.Html);
                    Workbook workbook = new Workbook(stream, loadOptions);

                    // Assume the first worksheet contains the imported table.
                    Worksheet sheet = workbook.Worksheets[0];
                    Cells cells = sheet.Cells;

                    // Determine the used range.
                    int firstRow = cells.MinRow;
                    int firstColumn = cells.MinColumn;
                    int lastRow = cells.MaxDataRow;
                    int lastColumn = cells.MaxDataColumn;

                    if (lastRow < firstRow || lastColumn < firstColumn)
                    {
                        Console.WriteLine("No data was imported from the HTML file.");
                        return;
                    }

                    // Add a structured table (ListObject) over the imported range.
                    int tableIndex = sheet.ListObjects.Add(firstRow, firstColumn, lastRow, lastColumn, true);
                    ListObject table = sheet.ListObjects[tableIndex];
                    table.DisplayName = "ImportedHtmlTable"; // Set table name
                    table.TableStyleType = TableStyleType.TableStyleMedium9;

                    // Auto‑fit columns for better appearance.
                    sheet.AutoFitColumns();

                    // Save the workbook.
                    workbook.Save(outputFilePath, SaveFormat.Xlsx);
                    Console.WriteLine($"HTML table successfully imported and saved as \"{outputFilePath}\".");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during the import process:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
