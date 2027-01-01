using System;
using System.IO;
using System.Drawing;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Define input workbook file names (moderate size files)
        string[] inputFiles = { "Sample1.xlsx", "Sample2.xlsx", "Sample3.xlsx" };
        string outputFile = "CombinedResult.xlsx";

        try
        {
            // Ensure each input workbook exists; if not, create a simple workbook with sample data
            for (int i = 0; i < inputFiles.Length; i++)
            {
                if (!File.Exists(inputFiles[i]))
                {
                    CreateSampleWorkbook(inputFiles[i], $"Sheet{i + 1}", $"Data from {inputFiles[i]}");
                    Console.WriteLine($"Created sample workbook: {inputFiles[i]}");
                }
                else
                {
                    Console.WriteLine($"Found existing workbook: {inputFiles[i]}");
                }
            }

            // Load the first workbook as the destination
            Workbook combined = new Workbook(inputFiles[0]);

            // Combine the remaining workbooks into the destination workbook
            for (int i = 1; i < inputFiles.Length; i++)
            {
                try
                {
                    Workbook source = new Workbook(inputFiles[i]);
                    combined.Combine(source);
                    Console.WriteLine($"Combined workbook: {inputFiles[i]}");
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine($"Failed to combine '{inputFiles[i]}': {ex.Message}");
                }
            }

            // Save the combined workbook
            combined.Save(outputFile, SaveFormat.Xlsx);
            Console.WriteLine($"Workbooks combined successfully into: {outputFile}");

            // Verify the result
            Console.WriteLine($"Combined workbook contains {combined.Worksheets.Count} worksheets:");
            foreach (Worksheet ws in combined.Worksheets)
            {
                Console.WriteLine($"- {ws.Name}");
            }

            // Optionally, save the combined workbook in another format (e.g., PDF) to demonstrate further usage
            string pdfOutput = Path.ChangeExtension(outputFile, ".pdf");
            combined.Save(pdfOutput, SaveFormat.Pdf);
            Console.WriteLine($"Combined workbook also saved as PDF: {pdfOutput}");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("An error occurred during workbook combination:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }

    /// <summary>
    /// Creates a simple workbook with one worksheet, writes a header and a single data row.
    /// </summary>
    /// <param name="filePath">Path where the workbook will be saved.</param>
    /// <param name="sheetName">Name of the worksheet.</param>
    /// <param name="cellValue">Value to place in cell A1.</param>
    private static void CreateSampleWorkbook(string filePath, string sheetName, string cellValue)
    {
        // Initialize a new workbook (default format is XLSX)
        Workbook wb = new Workbook();

        // Rename the default worksheet
        Worksheet ws = wb.Worksheets[0];
        ws.Name = sheetName;

        // Write sample data
        ws.Cells["A1"].PutValue(cellValue);
        ws.Cells["A2"].PutValue(DateTime.Now);
        ws.Cells["B1"].PutValue("Generated");
        ws.Cells["B2"].PutValue(12345);

        // Apply a simple style for visual distinction
        Style style = wb.CreateStyle();
        style.Font.Name = "Calibri";
        style.Font.Size = 12;
        style.ForegroundColor = Color.LightYellow;
        style.Pattern = BackgroundType.Solid;
        ws.Cells["A1:B2"].SetStyle(style);

        // Save the workbook to the specified path
        wb.Save(filePath, SaveFormat.Xlsx);
    }
}