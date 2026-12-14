(function () {
  const MATRIZ_PERMISSOES = {
    administrado: {
      inicio: true,
      resultados: true,
      exportar_dados: true,
      importacoes: true,
      cadastro: true,
      alterar_senha: true
    },
    administrador: {
      inicio: true,
      resultados: true,
      exportar_dados: true,
      importacoes: true,
      cadastro: true,
      alterar_senha: true
    },
    analista: {
      inicio: true,
      resultados: true,
      exportar_dados: true,
      importacoes: true,
      cadastro: true,
      alterar_senha: true
    },
    diretor: {
      inicio: true,
      resultados: true,
      exportar_dados: true,
      importacoes: false,
      cadastro: false,
      alterar_senha: true
    },
    gerente: {
      inicio: true,
      resultados: true,
      exportar_dados: false,
      importacoes: false,
      cadastro: false,
      alterar_senha: true
    },
    supervisor: {
      inicio: true,
      resultados: true,
      exportar_dados: false,
      importacoes: false,
      cadastro: false,
      alterar_senha: true
    }
  };

  function garantirEstilosPermissao() {
    if (document.getElementById('estilo-sistema-permissoes')) return;
    const style = document.createElement('style');
    style.id = 'estilo-sistema-permissoes';
    style.textContent = `
      .permissao-oculta {
        display: none !important;
      }
      .permissao-bloqueada {
        opacity: 0.42 !important;
        pointer-events: none !important;
        cursor: not-allowed !important;
        filter: grayscale(40%);
        box-shadow: none !important;
      }
    `;
    document.head.appendChild(style);
  }

  function normalizarPerfil(valor) {
    return String(valor || '')
      .trim()
      .toLowerCase()
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '');
  }

  function obterUsuarioLogado() {
    try {
      const raw = localStorage.getItem('usuarioLogado');
      return raw ? JSON.parse(raw) : null;
    } catch (err) {
      console.error('Erro ao ler usuário logado:', err);
      return null;
    }
  }

  function obterPerfilUsuarioLogado() {
    const user = obterUsuarioLogado();
    if (!user) return null;
    return user.perfil || user.cargo || user.nivel || user.role || user.tipo || null;
  }

  function temPermissao(permissao) {
    const perfilNorm = normalizarPerfil(obterPerfilUsuarioLogado());
    const regras = MATRIZ_PERMISSOES[perfilNorm];
    if (!regras) return false;
    return Boolean(regras[permissao]);
  }

  function bloquearElementoClique(el, bloqueado) {
    if (!el) return;

    if (bloqueado) {
      el.classList.add('permissao-bloqueada');
      el.setAttribute('aria-disabled', 'true');
      if ('disabled' in el) {
        el.disabled = true;
      }
      if (!el.dataset.bloqueioHandlerAttached) {
        el.dataset.bloqueioHandlerAttached = '1';
        el.addEventListener(
          'click',
          function (ev) {
            if (el.classList.contains('permissao-bloqueada')) {
              ev.preventDefault();
              ev.stopPropagation();
              ev.stopImmediatePropagation();
            }
          },
          true
        );
      }
    } else {
      el.classList.remove('permissao-bloqueada');
      el.removeAttribute('aria-disabled');
      if ('disabled' in el) {
        el.disabled = false;
      }
    }
  }

  function aplicarPermissoesTela(container = document) {
    garantirEstilosPermissao();
    const root = container && typeof container.querySelectorAll === 'function' ? container : document;

    root.querySelectorAll('[data-permissao-ocultar]').forEach((el) => {
      const chave = String(el.getAttribute('data-permissao-ocultar') || '').trim();
      if (!chave) return;
      el.classList.toggle('permissao-oculta', !temPermissao(chave));
    });

    root.querySelectorAll('[data-permissao-bloquear]').forEach((el) => {
      const chave = String(el.getAttribute('data-permissao-bloquear') || '').trim();
      if (!chave) return;
      bloquearElementoClique(el, !temPermissao(chave));
    });
  }

  window.SistemaPermissoes = {
    temPermissao,
    aplicarPermissoesTela,
    obterPerfilUsuarioLogado
  };

  document.addEventListener('DOMContentLoaded', () => {
    aplicarPermissoesTela(document);
  });
})();