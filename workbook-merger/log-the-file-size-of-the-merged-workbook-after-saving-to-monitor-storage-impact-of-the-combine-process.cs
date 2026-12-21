// Title: How to log the file size of a merged workbook after using Workbook.Combine with Aspose.Cells in C#
// Common Searches: C# Aspose.Cells get file size of workbook after Combine | log size of combined Excel file using Aspose.Cells Workbook.Combine | measure storage usage of merged workbooks in .NET with Aspose.Cells | retrieve combined workbook length after saving as Xlsx in C# | determine megabytes of merged workbook using Aspose.Cells API
// Tags: Aspose.Cells Workbook.Combine file size | C# log merged workbook size | Aspose.Cells retrieve saved workbook length | measure Excel file size after combine .NET | FileInfo size calculation for Aspose.Cells workbook

using System;
using System.IO;
using Aspose.Cells;

// The example creates two temporary .xlsx workbooks, merges the first into the second with Workbook.Combine, saves the result, and then uses System.IO.FileInfo to output the combined workbook's size in bytes and megabytes, helping developers monitor storage impact of the merge.
class Program
{
    static void Main()
    {
        // Define temporary file paths
        string tempDir = Path.Combine(Path.GetTempPath(), "AsposeCellsMergeDemo");
        Directory.CreateDirectory(tempDir);

        string workbookPath1 = Path.Combine(tempDir, "Workbook1.xlsx");
        string workbookPath2 = Path.Combine(tempDir, "Workbook2.xlsx");
        string combinedPath = Path.Combine(tempDir, "CombinedWorkbook.xlsx");

        try
        {
            // -------------------------------------------------
            // 1. Create first workbook and add sample data
            // -------------------------------------------------
            Workbook wb1 = new Workbook();
            Worksheet ws1 = wb1.Worksheets[0];
            ws1.Name = "Source1";
            ws1.Cells["A1"].PutValue("Source Workbook 1");
            ws1.Cells["A2"].PutValue(DateTime.Now);
            ws1.Cells["B1"].PutValue(123);
            ws1.Cells["B2"].PutValue(456.78);
            wb1.Save(workbookPath1, SaveFormat.Xlsx);
            Console.WriteLine($"Created first workbook: {workbookPath1}");

            // -------------------------------------------------
            // 2. Create second workbook and add sample data
            // -------------------------------------------------
            Workbook wb2 = new Workbook();
            Worksheet ws2 = wb2.Worksheets[0];
            ws2.Name = "Source2";
            ws2.Cells["A1"].PutValue("Source Workbook 2");
            ws2.Cells["A2"].PutValue(DateTime.UtcNow);
            ws2.Cells["C1"].PutValue("Additional");
            ws2.Cells["C2"].PutValue(true);
            wb2.Save(workbookPath2, SaveFormat.Xlsx);
            Console.WriteLine($"Created second workbook: {workbookPath2}");

            // -------------------------------------------------
            // 3. Load the workbooks for merging
            // -------------------------------------------------
            Workbook sourceWorkbook = new Workbook(workbookPath1);
            Workbook destinationWorkbook = new Workbook(workbookPath2); // will receive the merge

            // -------------------------------------------------
            // 4. Combine the source workbook into the destination workbook
            // -------------------------------------------------
            destinationWorkbook.Combine(sourceWorkbook);
            Console.WriteLine("Workbooks combined successfully.");

            // -------------------------------------------------
            // 5. Save the combined workbook
            // -------------------------------------------------
            destinationWorkbook.Save(combinedPath, SaveFormat.Xlsx);
            Console.WriteLine($"Combined workbook saved to: {combinedPath}");

            // -------------------------------------------------
            // 6. Log the file size of the combined workbook
            // -------------------------------------------------
            FileInfo combinedInfo = new FileInfo(combinedPath);
            long sizeBytes = combinedInfo.Length;
            double sizeMegabytes = sizeBytes / (1024.0 * 1024.0);
            Console.WriteLine($"Combined workbook size: {sizeBytes} bytes ({sizeMegabytes:F2} MB)");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("An error occurred during the merge process:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
        finally
        {
            // Optional cleanup: uncomment the following lines if you want to delete temporary files after execution
            //try { if (File.Exists(workbookPath1)) File.Delete(workbookPath1); } catch { }
            //try { if (File.Exists(workbookPath2)) File.Delete(workbookPath2); } catch { }
            //try { if (File.Exists(combinedPath)) File.Delete(combinedPath); } catch { }
            //try { if (Directory.Exists(tempDir)) Directory.Delete(tempDir, true); } catch { }
        }
    }
}
