namespace HsaSample.SecurityTests;

static class Repo
{
    public static string Read(string relativePath)
    {
        var path = Path.Combine(Root, relativePath.Replace('/', Path.DirectorySeparatorChar));
        if (!File.Exists(path))
            throw new FileNotFoundException("Security test could not find " + relativePath);
        return File.ReadAllText(path);
    }

    public static string Root { get; } = Locate();

    static string Locate()
    {
        var overrideRoot = Environment.GetEnvironmentVariable("HSA_SAMPLE_ROOT");
        if (!string.IsNullOrWhiteSpace(overrideRoot))
            return Path.GetFullPath(overrideRoot);

        var dir = new DirectoryInfo(AppContext.BaseDirectory);
        while (dir is not null)
        {
            if (File.Exists(Path.Combine(dir.FullName, "web.config")) &&
                File.Exists(Path.Combine(dir.FullName, "login.asp")))
                return dir.FullName;
            dir = dir.Parent;
        }

        throw new InvalidOperationException("Could not find the hsa_sample root from the test output directory.");
    }
}
