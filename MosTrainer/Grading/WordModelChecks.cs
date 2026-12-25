using System.Text;
using System.Text.Json;
using System.Xml.Linq;
using MosTrainer.Office;

namespace MosTrainer.Grading;

internal static class WordModelChecks
{
    internal static CheckResult Check(dynamic doc, CheckArgs a)
    {
        var package = XDocument.Parse(Com.Str((object)doc.WordOpenXML));
        XNamespace pkg = "http://schemas.microsoft.com/office/2006/xmlPackage";
        XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        XNamespace wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
        XNamespace r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        XNamespace rel = "http://schemas.openxmlformats.org/package/2006/relationships";
        var parts = package.Root.Elements(pkg + "part").ToDictionary(p => (string)p.Attribute(pkg + "name"));
        var body = parts["/word/document.xml"].Descendants(w + "body").Single();
        var relationships = parts["/word/_rels/document.xml.rels"].Descendants(rel + "Relationship").ToList();
        bool found = false;
        foreach (var model in body.Descendants().Where(e => e.Name.LocalName == "model3d"))
        {
            string id = (string)model.Attribute(r + "embed");
            var relationship = relationships.SingleOrDefault(e => (string)e.Attribute("Id") == id);
            string target = (string)relationship?.Attribute("Target");
            if (target == null || (string)relationship.Attribute("TargetMode") == "External") continue;
            string path = target.StartsWith("/") ? target : "/word/" + target;
            if (!parts.TryGetValue(path, out var part)) continue;
            var binary = part.Element(pkg + "binaryData");
            if (binary == null) continue;
            byte[] data = Convert.FromBase64String(binary.Value);
            if (!Matches(data, a.Get("mesh_profile").Value)) continue;
            found = true;
            if (model.Ancestors(wp + "inline").Any()) return CheckResult.Ok();
        }
        return CheckResult.Fail(found ? "Đã có đúng mô hình Glasses; Wrap Text chưa là In Line with Text." : "Chưa có đúng mô hình 3D Glasses từ bộ dữ liệu của project.");
    }

    private static bool Matches(byte[] data, JsonElement expected)
    {
        // Word converts OBJ to embedded GLB. Compare geometry, so a renamed
        // file, resized model or changed camera is still the same Glasses asset.
        if (data.Length < 28 || BitConverter.ToUInt32(data, 0) != 0x46546c67 || BitConverter.ToUInt32(data, 4) != 2)
            throw new InvalidDataException("Chưa đọc được định dạng mô hình 3D này.");
        int jsonLength = checked((int)BitConverter.ToUInt32(data, 12));
        using var json = JsonDocument.Parse(Encoding.UTF8.GetString(data, 20, jsonLength).TrimEnd('\0', ' '));
        var root = json.RootElement;
        int binaryOffset = checked(28 + jsonLength);
        var min = Enumerable.Repeat(double.PositiveInfinity, 3).ToArray();
        var max = Enumerable.Repeat(double.NegativeInfinity, 3).ToArray();
        var sums = new double[3]; var squares = new double[3]; long count = 0;
        foreach (var mesh in root.GetProperty("meshes").EnumerateArray())
            foreach (var primitive in mesh.GetProperty("primitives").EnumerateArray())
            {
                if (primitive.TryGetProperty("mode", out var mode) && mode.GetInt32() != 4) return false;
                var accessor = root.GetProperty("accessors")[primitive.GetProperty("attributes").GetProperty("POSITION").GetInt32()];
                if (accessor.GetProperty("componentType").GetInt32() != 5126 || accessor.GetProperty("type").GetString() != "VEC3")
                    throw new InvalidDataException("Chưa đọc được tọa độ của mô hình 3D.");
                var view = root.GetProperty("bufferViews")[accessor.GetProperty("bufferView").GetInt32()];
                int start = checked(binaryOffset + Number(view, "byteOffset") + Number(accessor, "byteOffset"));
                int stride = Number(view, "byteStride", 12);
                int positions = accessor.GetProperty("count").GetInt32();
                JsonElement indices = default, indexView = default;
                int indexStart = 0, indexSize = 0, vertices = positions;
                if (primitive.TryGetProperty("indices", out var index))
                {
                    indices = root.GetProperty("accessors")[index.GetInt32()];
                    indexView = root.GetProperty("bufferViews")[indices.GetProperty("bufferView").GetInt32()];
                    indexSize = indices.GetProperty("componentType").GetInt32() switch { 5121 => 1, 5123 => 2, 5125 => 4, _ => throw new InvalidDataException("Chưa đọc được chỉ số mô hình 3D.") };
                    indexStart = checked(binaryOffset + Number(indexView, "byteOffset") + Number(indices, "byteOffset"));
                    vertices = indices.GetProperty("count").GetInt32();
                }
                if (vertices % 3 != 0 || vertices > data.Length) throw new InvalidDataException("Dữ liệu lưới 3D không hợp lệ.");
                for (int i = 0; i < vertices; i++)
                {
                    int at = checked(indexStart + i * indexSize);
                    int position = indexSize switch { 1 => data[at], 2 => BitConverter.ToUInt16(data, at), 4 => checked((int)BitConverter.ToUInt32(data, at)), _ => i };
                    if (position < 0 || position >= positions) throw new InvalidDataException("Chỉ số lưới 3D không hợp lệ.");
                    for (int axis = 0; axis < 3; axis++)
                    {
                        double value = BitConverter.ToSingle(data, checked(start + position * stride + axis * 4));
                        if (double.IsNaN(value) || double.IsInfinity(value)) return false;
                        min[axis] = Math.Min(min[axis], value); max[axis] = Math.Max(max[axis], value);
                        sums[axis] += value; squares[axis] += value * value;
                    }
                    count++;
                }
            }
        if (count == 0 || count != expected.GetProperty("vertices").GetInt64()) return false;
        for (int axis = 0; axis < 3; axis++)
            if (Math.Abs(min[axis] - expected.GetProperty("min")[axis].GetDouble()) > .001 ||
                Math.Abs(max[axis] - expected.GetProperty("max")[axis].GetDouble()) > .001 ||
                Math.Abs(sums[axis] / count - expected.GetProperty("mean")[axis].GetDouble()) > .001 ||
                Math.Abs(squares[axis] / count - expected.GetProperty("mean_square")[axis].GetDouble()) > .001) return false;
        return true;
    }
    private static int Number(JsonElement value, string name, int fallback = 0) => value.TryGetProperty(name, out var number) ? number.GetInt32() : fallback;
}
