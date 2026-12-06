using System.Security.Cryptography;
using Microsoft.Extensions.Configuration;

namespace CustomerOrderApi.Authentication;

/// <summary>Small configurable user store for the lab demo; replace it with ASP.NET Identity in production.</summary>
public sealed class DemoUserStore
{
    private readonly Dictionary<string, DemoUser> _users;

    public DemoUserStore(IConfiguration configuration)
    {
        _users = new Dictionary<string, DemoUser>(StringComparer.OrdinalIgnoreCase);
        foreach (var section in configuration.GetSection("ChatAuth:Users").GetChildren())
        {
            var username = section["Username"]?.Trim();
            var role = section["Role"]?.Trim();
            var passwordHash = section["PasswordHash"];
            if (string.IsNullOrWhiteSpace(username) || string.IsNullOrWhiteSpace(role) ||
                string.IsNullOrWhiteSpace(passwordHash))
            {
                continue;
            }

            _users[username] = new DemoUser(username, role, passwordHash);
        }

        if (_users.Count == 0)
        {
            throw new InvalidOperationException("Добавьте пользователей в секцию ChatAuth:Users конфигурации.");
        }
    }

    public DemoUser? Authenticate(string username, string password)
    {
        if (!_users.TryGetValue(username.Trim(), out var user) || !VerifyPassword(password, user.PasswordHash))
        {
            return null;
        }

        return user;
    }

    private static bool VerifyPassword(string password, string encodedHash)
    {
        // Format: pbkdf2-sha256$iterations$base64-salt$base64-hash
        var parts = encodedHash.Split('$');
        if (parts.Length != 4 || parts[0] != "pbkdf2-sha256" ||
            !int.TryParse(parts[1], out var iterations) || iterations < 100_000)
        {
            return false;
        }

        try
        {
            var salt = Convert.FromBase64String(parts[2]);
            var expected = Convert.FromBase64String(parts[3]);
            var actual = Rfc2898DeriveBytes.Pbkdf2(password, salt, iterations, HashAlgorithmName.SHA256, expected.Length);
            return CryptographicOperations.FixedTimeEquals(actual, expected);
        }
        catch (FormatException)
        {
            return false;
        }
    }
}

public sealed record DemoUser(string Username, string Role, string PasswordHash);
