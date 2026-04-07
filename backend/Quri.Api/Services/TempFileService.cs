namespace Quri.Api.Services;

public static class TempFileService
{
    public static async Task<string> SaveAsync(IFormFile file, string extension, CancellationToken cancellationToken)
    {
        var tempDirectory = Path.Combine(Path.GetTempPath(), "quri-api");
        Directory.CreateDirectory(tempDirectory);

        var filePath = Path.Combine(tempDirectory, $"{Guid.NewGuid():N}{extension}");
        await using var stream = File.Create(filePath);
        await file.CopyToAsync(stream, cancellationToken);
        return filePath;
    }

    public static void Cleanup(params string?[] filePaths)
    {
        foreach (var path in filePaths.Where(x => !string.IsNullOrWhiteSpace(x) && File.Exists(x)))
        {
            try { File.Delete(path!); } catch { }
        }
    }
}
