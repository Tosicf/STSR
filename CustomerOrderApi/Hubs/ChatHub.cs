using System.Collections.Concurrent;
using System.Security.Claims;
using System.Text.RegularExpressions;
using Microsoft.AspNetCore.Authorization;
using Microsoft.AspNetCore.SignalR;

namespace CustomerOrderApi.Hubs;

[Authorize]
public sealed class ChatHub : Hub
{
    private const int MaxMessageLength = 2_000;
    private const int MaxRoomLength = 40;
    private static readonly Regex RoomNamePattern = new("^[\\p{L}\\p{N}_-]{1,40}$", RegexOptions.Compiled);
    private static readonly ConcurrentDictionary<string, ConcurrentDictionary<string, byte>> ConnectionRooms = new();

    private string Username => Context.User?.FindFirstValue(ClaimTypes.NameIdentifier)
        ?? throw new HubException("Не удалось определить пользователя.");

    public override async Task OnConnectedAsync()
    {
        await Clients.Caller.SendAsync("ReceiveSystemMessage", $"Вы подключились как {Username}.");
        await Clients.Others.SendAsync("ReceiveSystemMessage", $"{Username} подключился к чату.");
        await base.OnConnectedAsync();
    }

    public override async Task OnDisconnectedAsync(Exception? exception)
    {
        ConnectionRooms.TryRemove(Context.ConnectionId, out _);
        await Clients.Others.SendAsync("ReceiveSystemMessage", $"{Username} отключился от чата.");
        await base.OnDisconnectedAsync(exception);
    }

    public Task SendMessageToAll(string message)
    {
        ValidateMessage(message);
        return Clients.All.SendAsync("ReceiveMessage", Username, message.Trim());
    }

    /// <summary>Отправляет личное сообщение администратору; администратор может ответить через SendPrivateMessage.</summary>
    public async Task SendMessageToAdmin(string message)
    {
        ValidateMessage(message);
        if (IsAdmin)
        {
            throw new HubException("Администратор отвечает пользователю через личный чат.");
        }

        await Clients.User("admin").SendAsync("ReceivePrivateMessage", Username, message.Trim());
        await Clients.Caller.SendAsync("ReceivePrivateMessage", Username, message.Trim());
    }

    /// <summary>Обычный пользователь может писать только администратору; администратор — любому пользователю.</summary>
    public async Task SendPrivateMessage(string targetUsername, string message)
    {
        ValidateMessage(message);
        var target = targetUsername?.Trim().ToLowerInvariant();
        if (string.IsNullOrWhiteSpace(target) || target.Length > 40 ||
            !Regex.IsMatch(target, "^[a-z0-9_.-]+$"))
        {
            throw new HubException("Некорректное имя получателя.");
        }

        if (!IsAdmin && target != "admin")
        {
            throw new HubException("Пользователь может отправлять личные сообщения только администратору.");
        }

        if (target == Username)
        {
            throw new HubException("Нельзя отправить сообщение самому себе.");
        }

        await Clients.User(target).SendAsync("ReceivePrivateMessage", Username, message.Trim());
        await Clients.Caller.SendAsync("ReceivePrivateMessage", Username, message.Trim());
    }

    public async Task JoinGroup(string groupName)
    {
        var room = NormalizeRoom(groupName);
        await Groups.AddToGroupAsync(Context.ConnectionId, room);
        ConnectionRooms.GetOrAdd(Context.ConnectionId, _ => new ConcurrentDictionary<string, byte>(StringComparer.OrdinalIgnoreCase))[room] = 0;
        await Clients.Group(room).SendAsync("ReceiveSystemMessage", $"{Username} присоединился к комнате {room}.");
    }

    public async Task LeaveGroup(string groupName)
    {
        var room = NormalizeRoom(groupName);
        await Clients.Group(room).SendAsync("ReceiveSystemMessage", $"{Username} покинул комнату {room}.");
        await Groups.RemoveFromGroupAsync(Context.ConnectionId, room);
        if (ConnectionRooms.TryGetValue(Context.ConnectionId, out var rooms))
        {
            rooms.TryRemove(room, out _);
            if (rooms.IsEmpty) ConnectionRooms.TryRemove(Context.ConnectionId, out _);
        }
    }

    public Task SendMessageToGroup(string groupName, string message)
    {
        ValidateMessage(message);
        var room = NormalizeRoom(groupName);
        if (!ConnectionRooms.TryGetValue(Context.ConnectionId, out var rooms) || !rooms.ContainsKey(room))
        {
            throw new HubException("Сначала присоединитесь к этой комнате.");
        }

        return Clients.Group(room).SendAsync("ReceiveMessage", Username, message.Trim());
    }

    private bool IsAdmin => Context.User?.IsInRole("Admin") == true;

    private static string NormalizeRoom(string? room)
    {
        var normalized = room?.Trim();
        if (string.IsNullOrWhiteSpace(normalized) || normalized.Length > MaxRoomLength ||
            !RoomNamePattern.IsMatch(normalized))
        {
            throw new HubException("Название комнаты: 1–40 букв, цифр, дефисов или символов подчёркивания.");
        }

        return normalized;
    }

    private static void ValidateMessage(string? message)
    {
        if (string.IsNullOrWhiteSpace(message))
        {
            throw new HubException("Сообщение не должно быть пустым.");
        }

        if (message.Trim().Length > MaxMessageLength)
        {
            throw new HubException($"Сообщение не должно превышать {MaxMessageLength} символов.");
        }
    }
}
