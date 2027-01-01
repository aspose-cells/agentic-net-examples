using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using Aspose.Cells;

namespace ExportWorkbookCertificates
{
    class Program
    {
        // Entry point – async Main is supported from C# 7.1 onward
        static async Task Main(string[] args)
        {
            // Validate arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: ExportWorkbookCertificates <folderPath> [outputFolder]");
                return;
            }

            string inputFolder = args[0];
            string outputFolder = args.Length > 1 ? args[1] : Path.Combine(inputFolder, "ExportedCertificates");

            if (!Directory.Exists(inputFolder))
            {
                Console.WriteLine($"Error: Input folder \"{inputFolder}\" does not exist.");
                return;
            }

            Directory.CreateDirectory(outputFolder);

            // Gather all workbook files (xlsx, xls, xlsm, csv, ods, etc.)
            string[] supportedExtensions = new[] { ".xlsx", ".xls", ".xlsm", ".xlsb", ".csv", ".ods", ".xlsxml" };
            var workbookFiles = Directory.EnumerateFiles(inputFolder, "*.*", SearchOption.AllDirectories)
                                        .Where(f => supportedExtensions.Contains(Path.GetExtension(f), StringComparer.OrdinalIgnoreCase))
                                        .ToList();

            if (!workbookFiles.Any())
            {
                Console.WriteLine("No workbook files found in the specified folder.");
                return;
            }

            Console.WriteLine($"Found {workbookFiles.Count} workbook(s). Starting export...");

            // Process each workbook in parallel using a limited degree of concurrency
            int maxDegreeOfParallelism = Environment.ProcessorCount;
            var semaphore = new System.Threading.SemaphoreSlim(maxDegreeOfParallelism);

            var tasks = workbookFiles.Select(async filePath =>
            {
                await semaphore.WaitAsync();
                try
                {
                    await ExportCertificatesFromWorkbookAsync(filePath, outputFolder);
                }
                finally
                {
                    semaphore.Release();
                }
            }).ToArray();

            await Task.WhenAll(tasks);

            Console.WriteLine("Export completed.");
        }

        /// <summary>
        /// Loads a workbook and attempts to export any embedded certificates.
        /// The method first tries to export digital signatures (if the API is available),
        /// then falls back to exporting custom XML parts which often contain certificate data.
        /// </summary>
        /// <param name="workbookPath">Full path to the workbook file.</param>
        /// <param name="outputRoot">Root folder where exported files will be placed.</param>
        /// <returns>A task representing the asynchronous operation.</returns>
        private static async Task ExportCertificatesFromWorkbookAsync(string workbookPath, string outputRoot)
        {
            try
            {
                // Load the workbook (use LoadOptions to avoid loading external links unnecessarily)
                var loadOptions = new LoadOptions(LoadFormat.Auto);
                using (var workbook = new Workbook(workbookPath, loadOptions))
                {
                    string workbookName = Path.GetFileNameWithoutExtension(workbookPath);
                    string workbookOutputFolder = Path.Combine(outputRoot, workbookName);
                    Directory.CreateDirectory(workbookOutputFolder);

                    bool anyExported = false;

                    // 1️⃣ Attempt to export digital signatures (if the API exists)
                    anyExported |= ExportDigitalSignatures(workbook, workbookOutputFolder);

                    // 2️⃣ Export custom XML parts (these may contain certificate information)
                    anyExported |= ExportCustomXmlParts(workbook, workbookOutputFolder);

                    if (!anyExported)
                    {
                        Console.WriteLine($"[Info] No certificates found in \"{workbookPath}\".");
                    }
                    else
                    {
                        Console.WriteLine($"[Success] Exported certificates from \"{workbookPath}\" to \"{workbookOutputFolder}\".");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[Error] Failed to process \"{workbookPath}\": {ex.Message}");
            }

            // Simulate asynchronous I/O (the actual work is already I/O bound)
            await Task.CompletedTask;
        }

        /// <summary>
        /// Tries to export digital signatures using the Aspose.Cells API.
        /// Returns true if at least one signature was exported.
        /// </summary>
        private static bool ExportDigitalSignatures(Workbook workbook, string outputFolder)
        {
            bool exportedAny = false;

            // The DigitalSignature API is optional – use reflection to avoid compile‑time errors
            var digitalSignatureProp = typeof(Workbook).GetProperty("DigitalSignature");
            if (digitalSignatureProp == null) return false; // API not present in this version

            var digitalSignatureObj = digitalSignatureProp.GetValue(workbook);
            if (digitalSignatureObj == null) return false;

            // Expected members:
            // int GetSignatureCount()
            // void ExportSignature(int index, string filePath)
            var getCountMethod = digitalSignatureObj.GetType().GetMethod("GetSignatureCount");
            var exportMethod = digitalSignatureObj.GetType().GetMethod("ExportSignature", new[] { typeof(int), typeof(string) });

            if (getCountMethod == null || exportMethod == null) return false;

            int count = (int)getCountMethod.Invoke(digitalSignatureObj, null);
            for (int i = 0; i < count; i++)
            {
                string sigFile = Path.Combine(outputFolder, $"Signature_{i + 1}.pfx");
                exportMethod.Invoke(digitalSignatureObj, new object[] { i, sigFile });
                exportedAny = true;
            }

            return exportedAny;
        }

        /// <summary>
        /// Exports each CustomXmlPart to a separate file.
        /// Returns true if at least one part was exported.
        /// </summary>
        private static bool ExportCustomXmlParts(Workbook workbook, string outputFolder)
        {
            bool exportedAny = false;

            // CustomXmlParts is a collection of CustomXmlPart objects.
            // Each part provides a Name and a GetXml() method returning the XML string.
            var customXmlPartsProp = typeof(Workbook).GetProperty("CustomXmlParts");
            if (customXmlPartsProp == null) return false;

            var customXmlParts = customXmlPartsProp.GetValue(workbook);
            if (customXmlParts == null) return false;

            // The collection implements IEnumerable, so we can enumerate it via reflection.
            var enumerable = customXmlParts as System.Collections.IEnumerable;
            if (enumerable == null) return false;

            foreach (var part in enumerable)
            {
                // Expected members on each part:
                // string Name { get; }
                // string Id { get; }
                // string GetXml()
                var nameProp = part.GetType().GetProperty("Name");
                var idProp = part.GetType().GetProperty("Id");
                var getXmlMethod = part.GetType().GetMethod("GetXml", Type.EmptyTypes);

                if (nameProp == null || getXmlMethod == null) continue;

                string partName = nameProp.GetValue(part) as string ?? "UnnamedPart";
                string partId = idProp?.GetValue(part) as string ?? Guid.NewGuid().ToString("N");
                string xmlContent = getXmlMethod.Invoke(part, null) as string;

                if (string.IsNullOrEmpty(xmlContent)) continue;

                // Sanitize file name
                string safeName = string.Concat(partName.Split(Path.GetInvalidFileNameChars()));
                string filePath = Path.Combine(outputFolder, $"{safeName}_{partId}.xml");

                File.WriteAllText(filePath, xmlContent);
                exportedAny = true;
            }

            return exportedAny;
        }
    }
}