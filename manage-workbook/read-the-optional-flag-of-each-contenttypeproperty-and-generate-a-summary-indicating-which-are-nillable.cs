using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Properties;

namespace ContentTypePropertyNillableSummary
{
    class Program
    {
        /// <summary>
        /// Entry point of the program.
        /// Usage:
        ///   dotnet run -- [path-to-workbook]
        /// If no path is supplied, a temporary workbook with sample ContentTypeProperties is created.
        /// The program enumerates all ContentTypeProperty items, reads their IsNillable flag,
        /// and prints a summary to the console.
        /// </summary>
        static void Main(string[] args)
        {
            try
            {
                Workbook workbook;
                string sourcePath = null;

                if (args.Length > 0 && File.Exists(args[0]))
                {
                    sourcePath = args[0];
                    Console.WriteLine($"Loading workbook from \"{sourcePath}\"...");
                    workbook = new Workbook(sourcePath);
                }
                else
                {
                    Console.WriteLine("No valid workbook path supplied. Creating a temporary workbook with sample ContentTypeProperties.");
                    workbook = CreateSampleWorkbook();
                }

                // Ensure the ContentTypeProperties collection is accessible
                ContentTypePropertyCollection ctProps = workbook.ContentTypeProperties;
                if (ctProps == null || ctProps.Count == 0)
                {
                    Console.WriteLine("The workbook does not contain any ContentTypeProperty items.");
                    return;
                }

                Console.WriteLine();
                Console.WriteLine("=== ContentTypeProperty Nillable Summary ===");
                int nillableCount = 0;
                for (int i = 0; i < ctProps.Count; i++)
                {
                    ContentTypeProperty prop = ctProps[i];
                    bool isNillable = prop.IsNillable;
                    if (isNillable) nillableCount++;

                    Console.WriteLine($"[{i}] Name: \"{prop.Name}\", Type: \"{prop.Type}\", IsNillable: {isNillable}");
                }

                Console.WriteLine();
                Console.WriteLine($"Total properties: {ctProps.Count}");
                Console.WriteLine($"Nillable properties: {nillableCount}");
                Console.WriteLine($"Non‑nillable properties: {ctProps.Count - nillableCount}");
                Console.WriteLine("=== End of Summary ===");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Creates a new Workbook instance and populates it with a few sample ContentTypeProperty items.
        /// This method is used when the user does not provide an existing workbook file.
        /// </summary>
        /// <returns>A Workbook containing sample ContentTypeProperty entries.</returns>
        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();

            // Add sample properties with varying IsNillable values
            // Signature: Add(string name, string value, string type = null)
            int idx1 = wb.ContentTypeProperties.Add("Author", "John Doe", "text");
            wb.ContentTypeProperties[idx1].IsNillable = true;

            int idx2 = wb.ContentTypeProperties.Add("CreatedDate", DateTime.Now.ToString("o"), "dateTime");
            wb.ContentTypeProperties[idx2].IsNillable = false;

            int idx3 = wb.ContentTypeProperties.Add("Revision", "1", "int");
            wb.ContentTypeProperties[idx3].IsNillable = true;

            // Save the temporary workbook to a known location for inspection (optional)
            string tempPath = Path.Combine(Path.GetTempPath(), "SampleContentTypeProperties.xlsx");
            wb.Save(tempPath);
            Console.WriteLine($"Sample workbook saved to \"{tempPath}\" for reference.");

            return wb;
        }
    }
}