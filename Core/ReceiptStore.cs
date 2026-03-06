using System;
using System.Collections.Generic;
using System.IO;
using System.Text.Json;

namespace REINFSignerPedroV2.Core
{
    /// <summary>
    /// Persiste em disco o mapeamento chaveNegocio → nrRecibo retornado pela Receita.
    /// Análogo ao DedupStore, mas guarda os recibos individuais por evento.
    /// Arquivos separados por ambiente: receipts_homolog.json / receipts_producao.json
    /// </summary>
    public sealed class ReceiptStore
    {
        private readonly string _filePath;

        // chaveNegocio → nrRecibo (ex: "R4010|12345678|2025-01|11122233344|2025-01-05|10001|100,00" → "1234-56-2025-01-...")
        private readonly Dictionary<string, string> _map = new(StringComparer.Ordinal);

        public ReceiptStore(string? customPath = null)
        {
            var baseDir = string.IsNullOrWhiteSpace(customPath)
                ? Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "REINFSignerPedroV2")
                : customPath;
            Directory.CreateDirectory(baseDir);
            _filePath = customPath != null && customPath.EndsWith(".json", StringComparison.OrdinalIgnoreCase)
                ? customPath
                : Path.Combine(baseDir, "receipts.json");
            Load();
        }

        // ---- Leitura ----

        /// <summary>Retorna o nrRecibo salvo para a chave, ou null se não existir.</summary>
        public string? GetRecibo(string key)
            => _map.TryGetValue(key, out var r) ? r : null;

        public bool HasRecibo(string key)
            => _map.ContainsKey(key);

        // ---- Escrita ----

        /// <summary>Salva (ou atualiza) o recibo para a chave.</summary>
        public void Set(string key, string nrRecibo)
        {
            _map[key] = nrRecibo;
            Save();
        }

        /// <summary>Salva múltiplos pares de uma vez (batch após flush de lote).</summary>
        public void SetMany(IEnumerable<(string key, string nrRecibo)> pairs)
        {
            bool changed = false;
            foreach (var (k, v) in pairs)
            {
                if (string.IsNullOrWhiteSpace(k) || string.IsNullOrWhiteSpace(v)) continue;
                _map[k] = v;
                changed = true;
            }
            if (changed) Save();
        }

        /// <summary>Remove o recibo de uma chave (ex: após exclusão de evento no eCAC).</summary>
        public bool Remove(string key)
        {
            if (_map.Remove(key)) { Save(); return true; }
            return false;
        }

        // ---- Persistência ----

        private void Load()
        {
            try
            {
                if (!File.Exists(_filePath)) return;
                var json = File.ReadAllText(_filePath);
                var dict = JsonSerializer.Deserialize<Dictionary<string, string>>(json);
                if (dict == null) return;
                foreach (var kv in dict)
                    if (!string.IsNullOrWhiteSpace(kv.Key) && !string.IsNullOrWhiteSpace(kv.Value))
                        _map[kv.Key] = kv.Value;
            }
            catch { /* ignora corrupção */ }
        }

        private void Save()
        {
            try
            {
                var json = JsonSerializer.Serialize(_map, new JsonSerializerOptions { WriteIndented = false });
                File.WriteAllText(_filePath, json);
            }
            catch { }
        }
    }
}