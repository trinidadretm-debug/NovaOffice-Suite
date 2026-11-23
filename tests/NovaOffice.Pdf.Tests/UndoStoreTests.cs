namespace NovaOffice.Pdf.Tests;

public class UndoStoreTests
{
    [Fact]
    public void OldSnapshotsSpillToDiskAndReadBack()
    {
        var dir = Path.Combine(Path.GetTempPath(), "NovaOfficeTests", Guid.NewGuid().ToString("N"));
        using var store = new PdfUndoStore(memoryBudget: 2500, directory: dir);
        var snapshots = Enumerable.Range(0, 10).Select(i => store.Add(Enumerable.Repeat((byte)i, 1000).ToArray())).ToList();
        store.Trim(snapshots[^1]);

        // Actual + como mucho 2 KB más en memoria; el resto en disco.
        Assert.True(snapshots[^1].InMemory);
        Assert.True(store.InMemoryCount <= 3);
        Assert.False(snapshots[0].InMemory);
        for (var i = 0; i < 10; i++)
            Assert.All(snapshots[i].Get(), b => Assert.Equal((byte)i, b));

        store.Dispose();
        // Los temporales se borran al cerrar.
        Assert.Empty(Directory.Exists(dir) ? Directory.GetFiles(dir) : Array.Empty<string>());
    }
}
