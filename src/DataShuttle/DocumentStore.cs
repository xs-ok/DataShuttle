using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Web.Script.Serialization;
using Word = Microsoft.Office.Interop.Word;

namespace DataShuttle
{
    /// <summary>
    /// Stores the document's Shuttle catalogue inside native Word document variables.
    /// The JSON is UTF-8, deflated and base64 encoded, then split into chunks because a
    /// Word variable has a finite string length. This travels with the Word document and needs
    /// no external database.
    /// </summary>
    public static class DocumentStore
    {
        private const string ChunkPrefix = "DSM_STATE_";
        private const int ChunkCharacters = 30000;

        private static JavaScriptSerializer CreateSerializer()
        {
            return new JavaScriptSerializer
            {
                MaxJsonLength = int.MaxValue,
                RecursionLimit = 100
            };
        }

        public static bool HasState(Word.Document doc)
        {
            foreach (Word.Variable variable in doc.Variables)
            {
                if (variable.Name != null && variable.Name.StartsWith(ChunkPrefix, StringComparison.Ordinal))
                    return true;
            }
            return false;
        }

        public static DocumentState Load(Word.Document doc)
        {
            var chunks = new SortedDictionary<int, string>();
            foreach (Word.Variable variable in doc.Variables)
            {
                string name = variable.Name;
                if (name == null || !name.StartsWith(ChunkPrefix, StringComparison.Ordinal)) continue;
                int index;
                if (!int.TryParse(name.Substring(ChunkPrefix.Length), out index)) continue;
                chunks[index] = variable.Value == null ? "" : Convert.ToString(variable.Value);
            }
            if (chunks.Count == 0) return new DocumentState();

            var encoded = new StringBuilder();
            for (int i = 0; i < chunks.Count; i++)
            {
                string chunk;
                if (!chunks.TryGetValue(i, out chunk))
                {
                    throw new ShuttleException("文档中的“数据穿梭”数据不完整，无法读取。可以恢复文档的上一个版本，或联系技术支持。");
                }
                encoded.Append(chunk);
            }

            try
            {
                byte[] compressed = Convert.FromBase64String(encoded.ToString());
                string json;
                using (var input = new MemoryStream(compressed))
                using (var deflate = new DeflateStream(input, CompressionMode.Decompress))
                using (var reader = new StreamReader(deflate, Encoding.UTF8))
                {
                    json = reader.ReadToEnd();
                }
                var state = CreateSerializer().Deserialize<DocumentState>(json) ?? new DocumentState();
                if (state.Items == null) state.Items = new List<DataItem>();
                if (state.History == null) state.History = new List<UpdateRecord>();
                foreach (var item in state.Items)
                {
                    if (item.Id == null) item.Id = "";
                    if (item.Name == null) item.Name = "";
                    if (item.Value == null) item.Value = "";
                }
                return state;
            }
            catch (ShuttleException)
            {
                throw;
            }
            catch (Exception ex)
            {
                throw new ShuttleException("文档中的“数据穿梭”数据无法解析，可能已损坏。请恢复文档的上一个版本，或联系技术支持。", ex);
            }
        }

        public static void Save(Word.Document doc, DocumentState state)
        {
            if (state == null) throw new ArgumentNullException("state");
            string json = CreateSerializer().Serialize(state);
            byte[] compressed;
            using (var output = new MemoryStream())
            {
                using (var deflate = new DeflateStream(output, CompressionMode.Compress, true))
                {
                    byte[] data = Encoding.UTF8.GetBytes(json);
                    deflate.Write(data, 0, data.Length);
                }
                compressed = output.ToArray();
            }
            string encoded = Convert.ToBase64String(compressed);
            var chunks = new List<string>();
            for (int offset = 0; offset < encoded.Length; offset += ChunkCharacters)
            {
                chunks.Add(encoded.Substring(offset, Math.Min(ChunkCharacters, encoded.Length - offset)));
            }
            if (chunks.Count == 0) chunks.Add("");

            var oldNames = new List<string>();
            foreach (Word.Variable variable in doc.Variables)
            {
                if (variable.Name != null && variable.Name.StartsWith(ChunkPrefix, StringComparison.Ordinal))
                    oldNames.Add(variable.Name);
            }
            foreach (string name in oldNames)
            {
                try { doc.Variables[name].Delete(); }
                catch { /* a variable may be locked by a protected document */ }
            }
            for (int i = 0; i < chunks.Count; i++)
            {
                doc.Variables.Add(ChunkPrefix + i.ToString("D4"), chunks[i]);
            }
        }
    }
}
