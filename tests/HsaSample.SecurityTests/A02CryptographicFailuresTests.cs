namespace HsaSample.SecurityTests;

public class A02CryptographicFailuresTests
{
    [Fact]
    public void SignInDoesNotCompareAStoredPlaintextPassword()
    {
        var source = Repo.Read("login.asp");
        SecurityAssert.Holds(!source.Contains("StrComp(NodeText(member, \"password\")", StringComparison.Ordinal),
            "login.asp compares the posted password with the plaintext password stored on the member.");
    }
}
