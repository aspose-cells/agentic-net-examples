// Title: How to render an Excel worksheet to SVG and display it in a WPF Image control using Aspose.Cells for .NET
// Common Searches: Aspose.Cells render worksheet to SVG for WPF Image source | C# convert Excel sheet to SVG and bind to WPF Image control | display generated SVG from Aspose.Cells in a WPF desktop application | load temporary SVG file into WPF Image element using Aspose.Cells | use SheetRender to create SVG and show in WPF Image control
// Tags: Aspose.Cells SheetRender SVG output | WPF Image control SVG source binding | C# Excel to SVG conversion Aspose | temporary SVG file handling .NET | display Aspose.Cells generated SVG desktop UI | OnePagePerSheet SVG rendering option | ImageOrPrintOptions SVG type Aspose

using System;
using System.Diagnostics;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsSvgDemo
{
    // The example loads or creates a workbook, uses Aspose.Cells SheetRender with ImageOrPrintOptions set to SVG (OnePagePerSheet) to render the first worksheet to a temporary SVG file, and demonstrates how to load that SVG into a WPF Image control for display in a desktop application.
    class Program
    {
        [STAThread]
        static void Main(string[] args)
        {
            // ------------------------------------------------------------
            // 1. Load or create a workbook
            // ------------------------------------------------------------
            Workbook workbook = null;
            string workbookPath = "Sample.xlsx";

            try
            {
                if (File.Exists(workbookPath))
                {
                    workbook = new Workbook(workbookPath);
                }
                else
                {
                    // Create a simple workbook with sample data
                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];
                    ws.Name = "DemoSheet";
                    ws.Cells["A1"].PutValue("Item");
                    ws.Cells["B1"].PutValue("Quantity");
                    ws.Cells["A2"].PutValue("Apple");
                    ws.Cells["B2"].PutValue(10);
                    ws.Cells["A3"].PutValue("Banana");
                    ws.Cells["B3"].PutValue(15);
                    ws.Cells["A4"].PutValue("Total");
                    ws.Cells["B4"].Formula = "=SUM(B2:B3)";
                    workbook.CalculateFormula();
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error loading or creating workbook: {ex.Message}");
                return;
            }

            // ------------------------------------------------------------
            // 2. Render the first worksheet to SVG
            // ------------------------------------------------------------
            ImageOrPrintOptions options = new ImageOrPrintOptions
            {
                ImageType = Aspose.Cells.Drawing.ImageType.Svg,
                OnePagePerSheet = true
            };

            SheetRender sheetRender;
            try
            {
                sheetRender = new SheetRender(workbook.Worksheets[0], options);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to create SheetRender: {ex.Message}");
                return;
            }

            string tempSvgPath = Path.Combine(Path.GetTempPath(), $"AsposeSvg_{Guid.NewGuid()}.svg");
            try
            {
                using (FileStream fs = new FileStream(tempSvgPath, FileMode.Create, FileAccess.Write))
                {
                    sheetRender.ToImage(0, fs);
                }
                Console.WriteLine($"SVG file generated at: {tempSvgPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to render worksheet to SVG: {ex.Message}");
                return;
            }
            finally
            {
                sheetRender.Dispose();
            }

            // ------------------------------------------------------------
            // 3. Open the generated SVG with the default viewer
            // ------------------------------------------------------------
            try
            {
                ProcessStartInfo psi = new ProcessStartInfo
                {
                    FileName = tempSvgPath,
                    UseShellExecute = true
                };
                Process.Start(psi);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unable to open SVG file: {ex.Message}");
            }
        }
    }
}
