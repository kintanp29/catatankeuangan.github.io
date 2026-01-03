const loginForm = document.getElementById('loginForm');

if (loginForm) {
  loginForm.addEventListener('submit', function (e) {
    e.preventDefault();

    const username = document.getElementById('username').value.trim();
    const password = document.getElementById('password').value.trim();

    if (username === 'admin' && password === 'admin123') {
      localStorage.setItem('isLoggedIn', 'true');
      localStorage.setItem('role', 'admin');
      window.location.href = 'index.html';
    }
    else if (username === 'user' && password === 'user123') {
      localStorage.setItem('isLoggedIn', 'true');
      localStorage.setItem('role', 'user');
      window.location.href = 'index.html';
    }
    else {
      alert('Username atau password salah!');
    }
  });
}
