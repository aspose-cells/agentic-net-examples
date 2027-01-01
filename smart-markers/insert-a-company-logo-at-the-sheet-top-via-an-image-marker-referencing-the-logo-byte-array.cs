// Title: Insert a company logo into the top of an Excel sheet using an image smart marker with Aspose.Cells for .NET (C#)
// Common Searches: how to use image smart markers to add a logo in Aspose.Cells C# | binding a byte array to an image smart marker in Aspose.Cells .NET | Aspose.Cells WorkbookDesigner insert image from byte array example | place company logo at cell A2 using smart markers Aspose.Cells | generate Excel report with logo using Aspose.Cells smart markers C# | load PNG into byte[] and display via smart marker Aspose.Cells | Aspose.Cells setdatasource image collection for smart marker
// Tags: image smart marker insertion Aspose.Cells | byte array logo binding WorkbookDesigner | C# generate Excel report with logo | Aspose.Cells setdatasource for image data | place image marker in specific cell Aspose.Cells

using System;
using System.Collections;
using System.IO;
using Aspose.Cells;

namespace InsertLogoDemo
{
    // Simple data class that holds the logo as a byte array.
    // The example loads a logo file into a byte array, creates a workbook, adds an image smart marker "&=$Logo" to cell A2, builds a CompanyInfo object containing the logo bytes, sets this object as the data source for WorkbookDesigner, processes the smart markers, and saves the result as ReportWithLogo.xlsx.
    public class CompanyInfo
    {
        public byte[] Logo { get; set; }
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Path to the logo image file (PNG, JPG, etc.). Adjust if necessary.
            const string logoFilePath = "logo.png";

            // Verify that the logo file exists before proceeding.
            if (!File.Exists(logoFilePath))
            {
                Console.Error.WriteLine($"Error: Logo file not found at '{Path.GetFullPath(logoFilePath)}'.");
                return;
            }

            try
            {
                // Load the logo into a byte array.
                byte[] logoBytes = File.ReadAllBytes(logoFilePath);

                // -----------------------------------------------------------------
                // 1. Create a workbook and place an image marker where the logo
                //    should appear. The marker syntax for an image smart marker is
                //    "&=$PropertyName". The property name must match the property
                //    in the data source (Logo in this case).
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Report";

                // Optional title.
                sheet.Cells["A1"].PutValue("Company Report");

                // Place the image marker in cell A2.
                sheet.Cells["A2"].PutValue("&=$Logo");

                // -----------------------------------------------------------------
                // 2. Prepare the data source. Aspose.Cells expects a collection
                //    (e.g., ArrayList) when using smart markers that repeat rows,
                //    but a single object works as well. Here we use a collection
                //    with one element for clarity.
                // -----------------------------------------------------------------
                CompanyInfo info = new CompanyInfo { Logo = logoBytes };
                ArrayList dataSource = new ArrayList { info };

                // -----------------------------------------------------------------
                // 3. Bind the data source to the workbook designer and process.
                // -----------------------------------------------------------------
                WorkbookDesigner designer = new WorkbookDesigner(workbook);
                // The first argument is the name used in the marker (optional when
                // using a collection). Using "Data" keeps the example explicit.
                designer.SetDataSource("Data", dataSource);
                designer.Process();

                // -----------------------------------------------------------------
                // 4. Save the resulting workbook.
                // -----------------------------------------------------------------
                const string outputPath = "ReportWithLogo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{Path.GetFullPath(outputPath)}'.");
            }
            catch (Exception ex)
            {
                // Any unexpected exception is reported to the console.
                Console.Error.WriteLine($"An error occurred: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
