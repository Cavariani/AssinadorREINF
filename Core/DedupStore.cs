using System;
using System.Collections.Generic;
using System.IO;
using System.Text.Json;

namespace REINFSignerPedroV2.Core
{
    /// Armazena, em disco, as chaves (business keys) de eventos já enviados.
    public sealed class DedupStore
    {
        private readonly string _filePath;
        private readonly HashSet<string> _set = new(StringComparer.Ordinal);

        public DedupStore(string? customPath = null)
        {
            var baseDir = string.IsNullOrWhiteSpace(customPath)
                ? Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "REINFSignerPedroV2")
                : customPath;

            Directory.CreateDirectory(baseDir);
            _filePath = Path.Combine(baseDir, "dedup.json");

            try
            {
                if (File.Exists(_filePath))
                {
                    var json = File.ReadAllText(_filePath);
                    var list = JsonSerializer.Deserialize<List<string>>(json) ?? new List<string>();
                    foreach (var k in list) _set.Add(k);
                }
            }
            catch { /* ignora erros de leitura/corrupção */ }
        }

        public bool Contains(string key) => _set.Contains(key);

        public void Add(string key)
        {
            if (_set.Add(key)) Save();
        }

        public void AddMany(IEnumerable<string> keys)
        {
            bool changed = false;
            foreach (var k in keys) if (_set.Add(k)) changed = true;
            if (changed) Save();
        }

        private void Save()
        {
            try
            {
                var json = JsonSerializer.Serialize(_set, new JsonSerializerOptions { WriteIndented = false });
                File.WriteAllText(_filePath, json);
            }
            catch { /* ignora erros de gravação */ }
        }

        public bool Remove(string key)
        {
            if (string.IsNullOrWhiteSpace(key)) return false;
            if (_set.Remove(key))
            {
                Save();
                return true;
            }
            return false;
        }

        public int RemoveKeys(IEnumerable<string> keys)
        {
            if (keys == null) return 0;
            int removed = 0;
            foreach (var k in keys)
            {
                if (!string.IsNullOrWhiteSpace(k) && _set.Remove(k))
                    removed++;
            }
            if (removed > 0) Save();
            return removed;
        }



    }
}
