(() => {
  const $ = (id) => document.getElementById(id);
  const loginForm = $('loginForm');
  const loginError = $('loginError');
  const connectionState = $('connectionState');
  const messageArea = $('messageArea');
  const emptyState = $('emptyState');
  const messageForm = $('messageForm');
  const messageInput = $('messageInput');
  const toast = $('toast');
  let connection = null;
  let currentUser = null;
  let activeMode = 'all';
  let joinedRoom = null;
  let toastTimer;

  const roomPicker = $('roomPicker');
  const privateRecipient = $('privateRecipient');
  const roomName = $('roomName');
  const isAdmin = () => currentUser?.role.toLowerCase() === 'admin';
  const isConnected = () => connection?.state === signalR.HubConnectionState.Connected;

  function showToast(text) {
    toast.textContent = text;
    toast.classList.add('show');
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => toast.classList.remove('show'), 2800);
  }

  function setConnectionState(text, state = '') {
    connectionState.className = `connection-pill ${state}`;
    connectionState.querySelector('span').textContent = text;
  }

  function setSignedIn(user) {
    currentUser = user;
    loginForm.classList.add('hidden');
    $('signedIn').classList.remove('hidden');
    $('currentUsername').textContent = user.username;
    $('currentRole').textContent = user.role === 'Admin' ? 'Администратор' : 'Пользователь';
    $('avatar').textContent = user.username.slice(0, 1);
    $('privateRecipient').querySelector('input').placeholder = isAdmin() ? 'Кому ответить?' : 'Имя пользователя';
    updateComposer();
    updateModeControls();
  }

  function setSignedOut() {
    currentUser = null;
    loginForm.classList.remove('hidden');
    $('signedIn').classList.add('hidden');
    joinedRoom = null;
    if (connection) {
      connection.stop().catch(() => {});
      connection = null;
    }
    messageArea.querySelectorAll('.message').forEach((message) => message.remove());
    emptyState.classList.remove('hidden');
    setConnectionState('Не подключено');
    updateComposer();
    updateModeControls();
  }

  function renderMessage(kind, sender, text) {
    emptyState.classList.add('hidden');
    const row = document.createElement('article');
    row.className = `message ${kind}`;
    if (kind === 'system') {
      row.textContent = text;
    } else {
      const own = sender.toLowerCase() === currentUser?.username.toLowerCase();
      if (own) row.classList.add('own');
      const avatar = document.createElement('div');
      avatar.className = 'message-avatar';
      avatar.textContent = sender.slice(0, 1);
      const content = document.createElement('div');
      content.className = 'message-content';
      const meta = document.createElement('div');
      meta.className = 'message-meta';
      const name = document.createElement('span');
      name.className = 'message-name';
      name.textContent = sender;
      const time = document.createElement('time');
      time.className = 'message-time';
      time.dateTime = new Date().toISOString();
      time.textContent = new Intl.DateTimeFormat('ru-RU', { hour: '2-digit', minute: '2-digit' }).format(new Date());
      meta.append(name, time);
      const bubble = document.createElement('div');
      bubble.className = 'message-bubble';
      bubble.textContent = text;
      content.append(meta, bubble);
      row.append(avatar, content);
    }
    messageArea.append(row);
    messageArea.scrollTop = messageArea.scrollHeight;
  }

  function updateModeControls() {
    roomPicker.classList.toggle('hidden', activeMode !== 'group');
    privateRecipient.classList.toggle('hidden', activeMode !== 'admin' || !isAdmin());
    $('joinRoom').classList.toggle('hidden', Boolean(joinedRoom));
    $('leaveRoom').classList.toggle('hidden', !joinedRoom);
    $('welcomeBanner').classList.toggle('hidden', activeMode !== 'all' || messageArea.querySelectorAll('.message:not(.system)').length > 0);
    updateComposer();
  }

  function updateComposer() {
    const authorized = Boolean(currentUser && isConnected());
    const roomReady = activeMode !== 'group' || Boolean(joinedRoom);
    messageInput.disabled = !authorized || !roomReady;
    $('messageForm').querySelector('button').disabled = !authorized || !roomReady;
    if (!currentUser) messageInput.placeholder = 'Войдите, чтобы отправлять сообщения';
    else if (!authorized) messageInput.placeholder = 'Подключаемся к чату…';
    else if (!roomReady) messageInput.placeholder = 'Сначала войдите в комнату';
    else if (activeMode === 'admin' && !isAdmin()) messageInput.placeholder = 'Напишите личное сообщение администратору…';
    else if (activeMode === 'admin') messageInput.placeholder = 'Ответьте пользователю лично…';
    else if (activeMode === 'group') messageInput.placeholder = `Сообщение в ${joinedRoom}…`;
    else messageInput.placeholder = 'Напишите сообщение…';
  }

  function createConnection() {
    connection = new signalR.HubConnectionBuilder()
      .withUrl('/chatHub')
      .withAutomaticReconnect([0, 2000, 10000, 30000])
      .configureLogging(signalR.LogLevel.Warning)
      .build();

    connection.on('ReceiveMessage', (sender, text) => renderMessage('normal', sender, text));
    connection.on('ReceivePrivateMessage', (sender, text) => renderMessage('private', sender, text));
    connection.on('ReceiveSystemMessage', (text) => renderMessage('system', '', text));
    connection.onreconnecting(() => {
      setConnectionState('Переподключение…', 'reconnecting');
      updateComposer();
    });
    connection.onreconnected(async () => {
      setConnectionState('Подключено', 'connected');
      if (joinedRoom) await connection.invoke('JoinGroup', joinedRoom);
      updateComposer();
      showToast('Соединение восстановлено');
    });
    connection.onclose(() => {
      setConnectionState('Соединение закрыто');
      updateComposer();
    });
    return connection;
  }

  async function connect(user) {
    setSignedIn(user);
    setConnectionState('Подключение…', 'reconnecting');
    try {
      await createConnection().start();
      setConnectionState('Подключено', 'connected');
      updateComposer();
      $('welcomeBanner').classList.toggle('hidden', activeMode !== 'all');
      messageInput.focus();
    } catch (error) {
      console.error(error);
      setSignedOut();
      loginError.textContent = 'Не удалось подключиться к серверу. Попробуйте войти ещё раз.';
      showToast('Не удалось подключиться к серверу');
    }
  }

  loginForm.addEventListener('submit', async (event) => {
    event.preventDefault();
    loginError.textContent = '';
    const button = loginForm.querySelector('button[type="submit"]');
    button.disabled = true;
    try {
      const response = await fetch('/api/auth/login', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ username: $('username').value.trim(), password: $('password').value })
      });
      if (!response.ok) throw new Error(response.status === 401 ? 'Неверное имя пользователя или пароль.' : 'Не удалось выполнить вход.');
      const user = await response.json();
      $('password').value = '';
      await connect(user);
    } catch (error) {
      loginError.textContent = error.message;
    } finally {
      button.disabled = false;
    }
  });

  $('logoutButton').addEventListener('click', async () => {
    try {
      await fetch('/api/auth/logout', { method: 'POST' });
    } finally {
      setSignedOut();
      showToast('Вы вышли из чата');
    }
  });

  document.querySelectorAll('.channel[data-mode]').forEach((button) => {
    button.addEventListener('click', async () => {
      const nextMode = button.dataset.mode;
      if (activeMode === 'group' && nextMode !== 'group' && joinedRoom) await leaveCurrentRoom();
      activeMode = nextMode;
      document.querySelectorAll('.channel[data-mode]').forEach((item) => item.classList.toggle('active', item === button));
      const titles = {
        all: ['#', 'ОБЩЕНИЕ · ВСЕ УЧАСТНИКИ', 'Общий чат'],
        admin: ['↗', 'ЛИЧНЫЕ СООБЩЕНИЯ', isAdmin() ? 'Ответ пользователю' : 'Связаться с админом'],
        group: ['◈', 'ОБЩЕНИЕ · КОМНАТЫ', 'Комнаты']
      };
      const [icon, eyebrow, title] = titles[nextMode];
      $('chatIcon').textContent = icon;
      $('chatEyebrow').textContent = eyebrow;
      $('chatTitle').textContent = nextMode === 'group' && joinedRoom ? joinedRoom : title;
      updateModeControls();
      messageInput.focus();
    });
  });

  async function leaveCurrentRoom() {
    if (!joinedRoom || !isConnected()) return;
    const room = joinedRoom;
    try { await connection.invoke('LeaveGroup', room); } catch (error) { console.warn(error); }
    joinedRoom = null;
    updateModeControls();
  }

  $('joinRoom').addEventListener('click', async () => {
    if (!isConnected()) return showToast('Сначала войдите в аккаунт');
    const nextRoom = roomName.value;
    try {
      if (joinedRoom) await connection.invoke('LeaveGroup', joinedRoom);
      await connection.invoke('JoinGroup', nextRoom);
      joinedRoom = nextRoom;
      $('chatTitle').textContent = nextRoom;
      updateModeControls();
      messageInput.focus();
    } catch (error) {
      showToast(error.message || 'Не удалось войти в комнату');
    }
  });
  $('leaveRoom').addEventListener('click', leaveCurrentRoom);

  messageForm.addEventListener('submit', async (event) => {
    event.preventDefault();
    const text = messageInput.value.trim();
    if (!text || !isConnected()) return;
    try {
      if (activeMode === 'all') await connection.invoke('SendMessageToAll', text);
      else if (activeMode === 'group') await connection.invoke('SendMessageToGroup', joinedRoom, text);
      else if (isAdmin()) {
        const target = $('recipient').value.trim();
        if (!target) return showToast('Укажите имя пользователя для ответа');
        await connection.invoke('SendPrivateMessage', target, text);
      } else await connection.invoke('SendMessageToAdmin', text);
      messageInput.value = '';
      $('charCount').textContent = '0 / 2000';
      messageInput.focus();
    } catch (error) {
      showToast(error.message || 'Не удалось отправить сообщение');
    }
  });

  messageInput.addEventListener('input', () => {
    $('charCount').textContent = `${messageInput.value.length} / 2000`;
  });

  async function restoreSession() {
    try {
      const response = await fetch('/api/auth/me');
      if (response.ok) await connect(await response.json());
    } catch (error) {
      console.warn('Не удалось восстановить сессию:', error);
    }
  }
  updateModeControls();
  restoreSession();
})();
