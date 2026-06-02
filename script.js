/**
 * Lógica do Laboratório de IA para Gestores BB
 * 
 * ATENÇÃO:
 * Este script é estritamente didático e destinado para uso em sala de aula.
 * A autenticação é simulada usando localStorage no lado do cliente.
 * Não use esta abordagem em sistemas de produção.
 */

document.addEventListener('DOMContentLoaded', () => {
  // --- FLUXO DE LOGIN (login.html) ---
  const loginForm = document.getElementById('login-form');
  const loginAlert = document.getElementById('login-alert');
  const alertMessage = document.getElementById('alert-message');
  const usernameInput = document.getElementById('username');
  const passwordInput = document.getElementById('password');

  if (loginForm) {
    loginForm.addEventListener('submit', (e) => {
      e.preventDefault(); // Impede o envio do formulário padrão

      const username = usernameInput.value.trim();
      const password = passwordInput.value;

      // Validação das credenciais didáticas solicitadas
      if (username === 'gerente' && password === 'bbia2026') {
        // Sucesso no login fictício
        localStorage.setItem('bb_ia_logged_in', 'true');
        localStorage.setItem('bb_ia_user', 'Gerente');
        
        // Oculta alertas e redireciona
        loginAlert.style.display = 'none';
        window.location.href = 'dashboard.html';
      } else {
        // Falha no login
        let errorMsg = 'Usuário ou senha inválidos.';
        if (!username || !password) {
          errorMsg = 'Por favor, preencha todos os campos.';
        }
        
        // Exibe o alerta com a mensagem de erro
        alertMessage.textContent = errorMsg;
        loginAlert.style.display = 'flex';
        
        // Adiciona um feedback visual de erro nos campos
        usernameInput.style.borderColor = 'var(--error)';
        passwordInput.style.borderColor = 'var(--error)';

        // Remove a borda vermelha ao começar a digitar novamente
        [usernameInput, passwordInput].forEach(input => {
          input.addEventListener('input', function removeErrorBorder() {
            this.style.borderColor = '';
            this.removeEventListener('input', removeErrorBorder);
          });
        });
      }
    });
  }

  // --- FLUXO DE LOGOUT (dashboard.html) ---
  const btnLogout = document.getElementById('btn-logout');

  if (btnLogout) {
    btnLogout.addEventListener('click', () => {
      // Limpa os estados de login do localStorage
      localStorage.removeItem('bb_ia_logged_in');
      localStorage.removeItem('bb_ia_user');
      
      // Redireciona para a página inicial
      window.location.href = 'index.html';
    });
  }

  // --- CHECAGEM ADICIONAL DE SEGURANÇA NO DASHBOARD ---
  // Caso o usuário acesse o dashboard e de alguma forma passe pela tag <script> do head,
  // fazemos uma checagem em tempo de execução após o DOM carregar.
  if (window.location.pathname.includes('dashboard.html')) {
    if (localStorage.getItem('bb_ia_logged_in') !== 'true') {
      window.location.replace('login.html');
    }
  }
});
