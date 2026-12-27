using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsStrictComplianceDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path that typically requires elevated permissions (adjust if needed)
            string restrictedPath = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.System), "restricted_compliance_demo.xlsx");

            try
            {
                // Create a new workbook (default format is XLSX)
                Workbook workbook = new Workbook();

                // Access the first worksheet and put some sample data
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "DemoSheet";
                sheet.Cells["A1"].PutValue("Strict Compliance Demo");
                sheet.Cells["A2"].PutValue(DateTime.Now);

                // Enable strict OOXML compliance (ISO/IEC 29500-2008 Strict)
                workbook.Settings.Compliance = OoxmlCompliance.Iso29500_2008_Strict;

                Console.WriteLine("Compliance set to: " + workbook.Settings.Compliance);

                // Attempt to save the workbook to a location with insufficient permissions
                Console.WriteLine($"Attempting to save workbook to restricted location: {restrictedPath}");
                workbook.Save(restrictedPath, SaveFormat.Xlsx);
                Console.WriteLine("Workbook saved successfully (unexpected).");
            }
            catch (UnauthorizedAccessException uae)
            {
                Console.WriteLine("UnauthorizedAccessException caught: Insufficient permissions to write to the target location.");
                Console.WriteLine("Details: " + uae.Message);
            }
            catch (IOException ioex)
            {
                Console.WriteLine("IOException caught while attempting to save the workbook.");
                Console.WriteLine("Details: " + ioex.Message);
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected exception occurred:");
                Console.WriteLine("Type: " + ex.GetType().FullName);
                Console.WriteLine("Message: " + ex.Message);
            }
            finally
            {
                Console.WriteLine("Demo completed.");
            }
        }
    }
}