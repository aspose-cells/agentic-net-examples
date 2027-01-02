using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsCacheClearDemo
{
    // Simple configuration holder for cache directory.
    public static class Config
    {
        public static string FileCacheDirectory { get; set; }
    }

    // Custom cache implementation that stores workbook streams as files in a directory.
    public class FileCacheForStream
    {
        // Returns the full file path for a given cache uid.
        private string GetCacheFilePath(string uid)
        {
            if (string.IsNullOrEmpty(Config.FileCacheDirectory))
                throw new InvalidOperationException("Config.FileCacheDirectory must be set before using the cache.");

            return Path.Combine(Config.FileCacheDirectory, uid + ".bin");
        }

        // Returns the local file path (used as a URL placeholder).
        public string GetFileUrl(string uid) => GetCacheFilePath(uid);

        // Checks whether a cache file exists.
        public bool IsExisted(string uid) => File.Exists(GetCacheFilePath(uid));

        // Loads a cached stream.
        public Stream LoadStream(string uid)
        {
            string path = GetCacheFilePath(uid);
            if (!File.Exists(path))
                throw new FileNotFoundException($"Cache file not found for uid '{uid}'.", path);

            return new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read);
        }

        // Saves a stream to the cache.
        public void SaveStream(Stream source, string uid)
        {
            string path = GetCacheFilePath(uid);
            Directory.CreateDirectory(Path.GetDirectoryName(path));

            using (FileStream dest = new FileStream(path, FileMode.Create, FileAccess.Write, FileShare.None))
            {
                source.CopyTo(dest);
            }
        }

        // Deletes all cached files.
        public void ClearAll()
        {
            string cacheDir = Config.FileCacheDirectory;
            if (string.IsNullOrEmpty(cacheDir) || !Directory.Exists(cacheDir))
                return;

            foreach (string file in Directory.GetFiles(cacheDir))
            {
                try
                {
                    File.Delete(file);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to delete cache file '{file}': {ex.Message}");
                }
            }
        }
    }

    // Helper class that provides a public method to clear the custom engine's cache.
    public static class CacheHelper
    {
        /// <summary>
        /// Clears all cached workbook files stored by the custom <see cref="FileCacheForStream"/>.
        /// This forces a fresh computation the next time a workbook is requested.
        /// </summary>
        public static void ClearCache(FileCacheForStream cache)
        {
            try
            {
                cache.ClearAll();
                Console.WriteLine($"Cache cleared. All files removed from '{Config.FileCacheDirectory}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error while clearing cache: {ex.Message}");
            }
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // 1. Configure the cache directory.
            // -----------------------------------------------------------------
            string cachePath = Path.Combine(Path.GetTempPath(), "AsposeCellsCacheDemo");
            Config.FileCacheDirectory = cachePath;
            var cache = new FileCacheForStream();

            Console.WriteLine($"Cache directory set to: {Config.FileCacheDirectory}");

            // -----------------------------------------------------------------
            // 2. Create a workbook, modify it, and store it in the cache.
            // -----------------------------------------------------------------
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            ws.Cells["A1"].PutValue("Original");
            ws.Cells["B1"].PutValue(123);

            string uid = "demo1";
            try
            {
                using (MemoryStream ms = new MemoryStream())
                {
                    wb.Save(ms, SaveFormat.Xlsx);
                    ms.Position = 0;
                    cache.SaveStream(ms, uid);
                }

                Console.WriteLine($"Workbook saved to cache with uid '{uid}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving workbook to cache: {ex.Message}");
            }

            // -----------------------------------------------------------------
            // 3. Verify cache entry exists before clearing.
            // -----------------------------------------------------------------
            bool existsBefore = cache.IsExisted(uid);
            Console.WriteLine($"Cache entry exists before clear: {existsBefore}");

            // -----------------------------------------------------------------
            // 4. Clear the cache using the public helper method.
            // -----------------------------------------------------------------
            CacheHelper.ClearCache(cache);

            // -----------------------------------------------------------------
            // 5. Verify that the cache entry has been removed.
            // -----------------------------------------------------------------
            bool existsAfter = cache.IsExisted(uid);
            Console.WriteLine($"Cache entry exists after clear: {existsAfter}");

            // -----------------------------------------------------------------
            // 6. Clean up.
            // -----------------------------------------------------------------
            wb.Dispose();

            // Optional: delete the cache directory itself.
            // try { Directory.Delete(cachePath, true); } catch { }
        }
    }
}