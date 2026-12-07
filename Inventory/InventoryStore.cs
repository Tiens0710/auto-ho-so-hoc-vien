using System.IO;
using System.Text.Json;

namespace CmeDesktop.Inventory;

internal sealed record InventoryLocation(string Room, string Shelf);
internal sealed record InventoryMove(InventoryLocation From, InventoryLocation To, DateTimeOffset At);
internal sealed record InventoryItem(string Id, string Name, InventoryLocation Location, InventoryMove[] Moves)
{
    public string ShelfLabel => Location.Shelf.Length == 0 ? "Trong phòng" : Location.Shelf;
}

internal sealed class InventoryStore
{
    private readonly string path = Path.Combine(Environment.GetFolderPath(
        Environment.SpecialFolder.LocalApplicationData), "MTPC", "Inventory", "inventory.json");

    public InventoryItem[] Read()
    {
        try
        {
            using var file = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read | FileShare.Delete);
            return JsonSerializer.Deserialize<InventoryItem[]>(file)
                ?? throw new InvalidDataException("Tệp vật tư không chứa danh sách hợp lệ.");
        }
        catch (FileNotFoundException) { return []; }
        catch (DirectoryNotFoundException) { return []; }
    }

    public InventoryItem[] Save(string name, InventoryLocation location, string? movingId, out string savedId)
    {
        using var gate = new Mutex(false, "MTPC.Inventory.Save");
        try
        {
            if (!gate.WaitOne(TimeSpan.FromSeconds(3)))
                throw new IOException("Danh sách vật tư đang được cập nhật. Hãy lưu lại sau.");
        }
        catch (AbandonedMutexException) { }
        try
        {
            var items = Read().ToList();
            if (movingId is null)
            {
                string id;
                do { id = "VT-" + Guid.NewGuid().ToString("N")[..12].ToUpperInvariant(); }
                while (items.Exists(item => item.Id == id));
                savedId = id;
                items.Add(new InventoryItem(savedId, name, location, []));
            }
            else
            {
                savedId = movingId;
                var index = items.FindIndex(item => item.Id == movingId);
                if (index < 0) throw new InvalidDataException("Vật tư này không còn trong danh sách.");
                var item = items[index];
                if (item.Location == location) return items.ToArray();
                items[index] = item with
                {
                    Location = location,
                    Moves = [..item.Moves, new InventoryMove(item.Location, location, DateTimeOffset.UtcNow)]
                };
            }

            Directory.CreateDirectory(Path.GetDirectoryName(path)!);
            var temporary = path + ".tmp";
            using (var file = File.Create(temporary))
            {
                JsonSerializer.Serialize(file, items);
                file.Flush(flushToDisk: true);
            }
            File.Move(temporary, path, overwrite: true);
            return items.ToArray();
        }
        finally { gate.ReleaseMutex(); }
    }
}
