/**
 * PointClone — Google OAuth 2.0 & Gestão de Créditos Compartilhados do Ecossistema 4U.IA.BR
 * Compatível com KeepAi, FreePDF, WordClone, ExcelClone e todo o ecossistema 4U
 */

const GoogleAuth = {
    CLIENT_ID: '569266864432-pd09jbb5no9ekdhdr018fj643nopp817.apps.googleusercontent.com',
    ADMIN_EMAILS: ['fbr4g4@gmail.com', 'fb4g4@gmail.com'],
    STORAGE_USER: 'user_profile',
    STORAGE_CREDITS: 'user_credits',
    STORAGE_TOKEN: 'user_token',
    STORAGE_ROLE: 'user_role',
    DEFAULT_CREDITS: 10,
    ADMIN_CREDITS: 999999,

    tokenClient: null,
    currentUser: null,
    token: null,
    credits: 0,
    _initialized: false,

    init() {
        this.loadStoredSession();
        this.initTokenClient();
        this.renderAuthUI();
        this.syncWithBackend();

        if (this._initialized) return;
        this._initialized = true;

        // Fechar dropdown de usuário ao clicar fora
        document.addEventListener('click', (e) => {
            const dropdown = document.getElementById('userDropdownMenu');
            const avatarBtn = document.getElementById('userAvatarBtn');
            if (dropdown && !dropdown.classList.contains('hidden')) {
                if (avatarBtn && !avatarBtn.contains(e.target) && !dropdown.contains(e.target)) {
                    dropdown.classList.add('hidden');
                }
            }
        });
    },

    getLang() {
        return (typeof currentLang !== 'undefined' ? currentLang : (localStorage.getItem('office_lang') || 'pt'));
    },

    // 1. CARREGAR SESSÃO SALVA (Detecta login de qualquer app 4U no mesmo domínio)
    loadStoredSession() {
        try {
            const stored = localStorage.getItem(this.STORAGE_USER);
            const token = localStorage.getItem(this.STORAGE_TOKEN);
            if (stored) {
                this.currentUser = JSON.parse(stored);
                this.token = token || (this.currentUser && this.currentUser.token) || null;
                if (this.currentUser && this.token) {
                    this.currentUser.token = this.token;
                }
                const storedCredits = localStorage.getItem(this.STORAGE_CREDITS);

                if (this.isAdmin()) {
                    this.credits = this.ADMIN_CREDITS;
                } else {
                    this.credits = storedCredits !== null ? parseInt(storedCredits, 10) : this.DEFAULT_CREDITS;
                }
            }
        } catch (e) {
            console.warn('[GoogleAuth] Erro ao carregar sessão local:', e);
            this.currentUser = null;
            this.token = null;
            this.credits = 0;
        }
    },

    // 2. INICIALIZAR CLIENTE DO GOOGLE (GSI)
    initTokenClient() {
        if (typeof google === 'undefined' || !google.accounts || !google.accounts.oauth2) {
            setTimeout(() => this.initTokenClient(), 400);
            return;
        }

        try {
            this.tokenClient = google.accounts.oauth2.initTokenClient({
                client_id: this.CLIENT_ID,
                scope: 'https://www.googleapis.com/auth/userinfo.profile https://www.googleapis.com/auth/userinfo.email openid',
                callback: async (response) => {
                    if (response && response.access_token) {
                        await this.handleTokenResponse(response.access_token);
                    }
                },
                error_callback: (err) => {
                    console.error('[GoogleAuth] Erro no GSI:', err);
                }
            });
        } catch (e) {
            console.warn('[GoogleAuth] Erro ao inicializar initTokenClient:', e);
        }
    },

    // 3. FLUXO DE LOGIN
    signIn(onSuccess = null) {
        if (onSuccess) {
            this.pendingAction = onSuccess;
        }

        if (this.isLoggedIn()) {
            if (this.pendingAction) {
                const action = this.pendingAction;
                this.pendingAction = null;
                action();
            }
            return;
        }

        if (this.tokenClient) {
            this.tokenClient.requestAccessToken({ prompt: 'select_account' });
        } else {
            console.warn('[GoogleAuth] Cliente GSI ainda não carregado. Tentando novamente...');
            setTimeout(() => {
                if (this.tokenClient) {
                    this.tokenClient.requestAccessToken({ prompt: 'select_account' });
                } else {
                    alert(this.getLang() === 'en' ? 'Google services are loading, please try again in a few seconds.' : 'Os serviços do Google estão carregando. Tente novamente em instantes.');
                }
            }, 800);
        }
    },

    async handleTokenResponse(accessToken) {
        try {
            const userInfoRes = await fetch('https://www.googleapis.com/oauth2/v3/userinfo', {
                headers: { Authorization: `Bearer ${accessToken}` }
            });

            if (!userInfoRes.ok) {
                throw new Error('Falha ao obter perfil do Google.');
            }

            const googleUser = await userInfoRes.json();

            const backendRes = await fetch('api/auth.php?action=google', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({
                    access_token: accessToken,
                    email: googleUser.email,
                    name: googleUser.name || googleUser.given_name || 'Usuário 4U',
                    picture: googleUser.picture || ''
                })
            });

            const data = await backendRes.json();

            if (!data.success) {
                throw new Error(data.error || 'Erro na autenticação central.');
            }

            this.token = data.token;
            this.currentUser = {
                id: data.user.id,
                email: data.user.email,
                name: data.user.display_name || googleUser.name,
                givenName: googleUser.given_name || (data.user.display_name ? data.user.display_name.split(' ')[0] : 'Usuário'),
                picture: data.user.photo_url || googleUser.picture || '',
                isVip: data.user.is_vip,
                token: data.token
            };

            this.credits = data.user.credits;

            // Salva chaves unificadas compartilhadas do ecossistema 4U
            localStorage.setItem(this.STORAGE_USER, JSON.stringify(this.currentUser));
            localStorage.setItem(this.STORAGE_TOKEN, this.token);
            localStorage.setItem(this.STORAGE_CREDITS, String(this.credits));
            localStorage.setItem(this.STORAGE_ROLE, this.isAdmin() ? 'admin' : 'user');

            this.renderAuthUI();
            this.closeAuthModal();

            if (this.pendingAction) {
                const action = this.pendingAction;
                this.pendingAction = null;
                action();
            }
        } catch (e) {
            console.error('[GoogleAuth] Erro ao processar login:', e);
            alert('Erro no login Google: ' + e.message);
        }
    },

    // 4. SINCRONIZAR SALDO COM O BACKEND
    async syncWithBackend() {
        if (!this.token) return;
        try {
            const res = await fetch('api/auth.php?action=sync', {
                headers: { Authorization: `Bearer ${this.token}` }
            });
            if (res.ok) {
                const data = await res.json();
                if (data.success && data.user) {
                    this.credits = data.user.credits;
                    localStorage.setItem(this.STORAGE_CREDITS, String(this.credits));
                    this.updateCreditsBadge();
                }
            } else if (res.status === 401) {
                console.warn('[GoogleAuth] Token expirado ou inválido no servidor. Limpando credenciais locais...');
                this.signOut(false);
            }
        } catch (e) {
            console.warn('[GoogleAuth] Falha na sincronização em segundo plano:', e);
        }
    },

    // 5. LOGOUT
    async signOut(callBackend = true) {
        try {
            if (callBackend && this.token) {
                fetch('api/auth.php?action=logout', {
                    method: 'POST',
                    headers: { Authorization: `Bearer ${this.token}` }
                }).catch(() => {});
            }
        } catch (e) {}

        this.currentUser = null;
        this.token = null;
        this.credits = 0;

        localStorage.removeItem(this.STORAGE_USER);
        localStorage.removeItem(this.STORAGE_TOKEN);
        localStorage.removeItem(this.STORAGE_CREDITS);
        localStorage.removeItem(this.STORAGE_ROLE);

        this.renderAuthUI();
        this.closeUserDropdown();
    },

    // 6. CHECAGEM DE STATUS & CRÉDITOS
    isLoggedIn() {
        return Boolean(this.currentUser && this.currentUser.email);
    },

    isAdmin() {
        if (!this.currentUser || !this.currentUser.email) return false;
        return this.ADMIN_EMAILS.includes(this.currentUser.email.toLowerCase().trim());
    },

    hasCredits() {
        return true;
    },

    async consumeCredit() {
        return true;
    },

    // 7. RENDERIZAÇÃO DA INTERFACE (HEADER)
    renderAuthUI() {
        const container = document.getElementById('googleAuthContainer');
        if (!container) return;

        const isEn = this.getLang() === 'en';

        if (!this.isLoggedIn()) {
            container.innerHTML = `
                <div class="flex items-center gap-1.5">
                    <button type="button" onclick="GoogleAuth.openCreditsModal('support')" class="flex items-center gap-1 px-2.5 py-1 rounded bg-amber-500/15 border border-amber-500/40 text-amber-600 dark:text-amber-400 font-extrabold text-xs shadow-sm hover:border-amber-400 transition-all cursor-pointer" title="${isEn ? '100% Free — Support / Donate' : '100% Gratuito — Apoiar / Doar'}">
                        <span>☕</span>
                        <span>${isEn ? 'Support' : 'Apoiar'}</span>
                    </button>
                    <button onclick="GoogleAuth.signIn()" class="flex items-center gap-1.5 px-2.5 py-1 rounded bg-white hover:bg-gray-100 text-gray-800 font-bold text-xs shadow-sm border border-gray-300 transition-all cursor-pointer" title="${isEn ? 'Sign in with Google' : 'Entrar com Conta Google'}">
                        <svg viewBox="0 0 24 24" width="13" height="13">
                            <path fill="#4285F4" d="M22.56 12.25c0-.78-.07-1.53-.2-2.25H12v4.26h5.92c-.26 1.37-1.04 2.53-2.21 3.31v2.77h3.57c2.08-1.92 3.28-4.74 3.28-8.09z"/>
                            <path fill="#34A853" d="M12 23c2.97 0 5.46-.98 7.28-2.66l-3.57-2.77c-.98.66-2.23 1.06-3.71 1.06-2.86 0-5.29-1.93-6.16-4.53H2.18v2.84C3.99 20.53 7.7 23 12 23z"/>
                            <path fill="#FBBC05" d="M5.84 14.09c-.22-.66-.35-1.36-.35-2.09s.13-1.43.35-2.09V7.06H2.18C1.43 8.55 1 10.22 1 12s.43 3.45 1.18 4.94l2.85-2.22.81-.63z"/>
                            <path fill="#EA4335" d="M12 5.38c1.62 0 3.06.56 4.21 1.64l3.15-3.15C17.45 2.09 14.97 1 12 1 7.7 1 3.99 3.47 2.18 7.06l3.66 2.84c.87-2.6 3.3-4.52 6.16-4.52z"/>
                        </svg>
                        <span>${isEn ? 'Google Login' : 'Entrar com Google'}</span>
                    </button>
                </div>
            `;
        } else {
            const avatar = this.currentUser.picture || 'https://www.gravatar.com/avatar/?d=mp';
            const name = this.currentUser.givenName || this.currentUser.name || 'Conta 4U';
            const creditsText = this.isAdmin() ? '∞ VIP' : `${this.credits}`;

            container.innerHTML = `
                <div class="relative flex items-center gap-1.5">
                    <!-- Botão Apoiar / Doar -->
                    <button onclick="GoogleAuth.openCreditsModal('support')" class="flex items-center gap-1 px-2.5 py-0.5 rounded-full bg-amber-500/15 border border-amber-500/40 text-amber-600 dark:text-amber-400 font-extrabold text-xs shadow-sm hover:border-amber-400 transition-all cursor-pointer" title="${isEn ? '100% Free — Support / Donate' : '100% Gratuito — Apoiar / Doar'}">
                        <span class="text-xs">☕</span>
                        <span id="creditsCountDisplay">${isEn ? 'Support' : 'Apoiar'}</span>
                    </button>

                    <!-- Botão Perfil Usuário -->
                    <button id="userAvatarBtn" onclick="GoogleAuth.toggleUserDropdown()" class="flex items-center gap-1.5 p-0.5 pl-1 pr-2 rounded-full bg-gray-200 dark:bg-gray-800 border border-gray-300 dark:border-gray-700 hover:border-[#c43e1c] transition-all cursor-pointer">
                        <img src="${avatar}" alt="${name}" class="w-5 h-5 rounded-full object-cover">
                        <span class="text-xs font-semibold max-w-[80px] truncate text-gray-800 dark:text-gray-200">${name}</span>
                        <i class="fa-solid fa-chevron-down text-[9px] text-gray-400"></i>
                    </button>

                    <!-- Dropdown de Usuário -->
                    <div id="userDropdownMenu" class="hidden absolute right-0 top-9 w-60 bg-white text-gray-800 border border-gray-200 dark:border-gray-700 rounded-xl p-3 shadow-2xl z-50 text-left">
                        <div class="flex items-center gap-2.5 pb-2.5 border-b border-gray-200">
                            <img src="${avatar}" class="w-8 h-8 rounded-full border border-orange-500/40 object-cover">
                            <div class="overflow-hidden">
                                <div class="text-xs font-bold text-gray-900 truncate">${this.currentUser.name}</div>
                                <div class="text-[10px] text-gray-500 truncate">${this.currentUser.email}</div>
                                <span class="inline-block mt-0.5 px-1.5 py-0.2 rounded-full bg-orange-500/10 text-[#c43e1c] text-[9px] font-extrabold uppercase">
                                    ${this.isAdmin() ? '⭐ Admin VIP' : 'Conta 4U'}
                                </span>
                            </div>
                        </div>

                        <div class="py-2 space-y-1">
                            <div class="flex items-center justify-between text-xs px-2 py-1 rounded bg-emerald-50 border border-emerald-200">
                                <span class="text-emerald-800">${isEn ? 'Free AI:' : 'IA Gratuita:'}</span>
                                <span class="font-extrabold text-emerald-700">⚡ Local + ☁️ Groq</span>
                            </div>
                            <button onclick="GoogleAuth.openCreditsModal('support'); GoogleAuth.closeUserDropdown();" class="w-full flex items-center justify-between px-2 py-1.5 rounded text-xs font-bold text-amber-700 bg-amber-500/10 hover:bg-amber-500/20 transition-colors cursor-pointer">
                                <span>☕ ${isEn ? 'Support / Donate (Optional)' : 'Apoiar / Doar (Opcional)'}</span>
                                <span>❤️</span>
                            </button>
                            <a href="../index.php" class="flex items-center gap-2 px-2 py-1.5 rounded text-xs text-gray-700 hover:bg-gray-100 transition-colors">
                                <i class="fa-solid fa-th-large text-gray-400"></i>
                                <span>${isEn ? 'OfficeClone Suite' : 'Suíte OfficeClone'}</span>
                            </a>
                        </div>

                        <div class="pt-2 border-t border-gray-200">
                            <button onclick="GoogleAuth.signOut()" class="w-full flex items-center justify-center gap-2 px-3 py-1.5 rounded-lg bg-red-500/10 hover:bg-red-500/20 text-red-600 text-xs font-bold transition-all cursor-pointer">
                                <i class="fa-solid fa-arrow-right-from-bracket"></i>
                                <span>${isEn ? 'Sign Out' : 'Sair da Conta'}</span>
                            </button>
                        </div>
                    </div>
                </div>
            `;
        }
    },

    updateCreditsBadge() {
        const display = document.getElementById('creditsCountDisplay');
        if (display) {
            display.textContent = this.isAdmin() ? '∞ VIP' : `${this.credits}`;
        }
    },

    toggleUserDropdown() {
        const dropdown = document.getElementById('userDropdownMenu');
        if (dropdown) dropdown.classList.toggle('hidden');
    },

    closeUserDropdown() {
        const dropdown = document.getElementById('userDropdownMenu');
        if (dropdown) dropdown.classList.add('hidden');
    },

    requireAuthForAi(featureName = 'ExcelClone IA', callback = null) {
        if (!this.isLoggedIn()) {
            this.openAuthModal(featureName, callback);
            return false;
        }
        if (!this.hasCredits(1)) {
            this.openCreditsModal('insufficient');
            return false;
        }
        if (callback) {
            callback();
        }
        return true;
    },

    // 8. MODAL DE AVISO: LOGIN GOOGLE OBRIGATÓRIO
    openAuthModal(featureName = 'ExcelClone IA', onSuccess = null) {
        if (onSuccess) {
            this.pendingAction = onSuccess;
        }
        let modal = document.getElementById('googleAuthPromptModal');
        const isEn = this.getLang() === 'en';

        if (!modal) {
            modal = document.createElement('div');
            modal.id = 'googleAuthPromptModal';
            modal.className = 'fixed inset-0 z-50 flex items-center justify-center p-4 bg-black/70 backdrop-blur-sm select-none';
            document.body.appendChild(modal);
        }

        modal.innerHTML = `
            <div class="bg-white border border-gray-300 rounded-2xl p-6 max-w-md w-full shadow-2xl relative text-left">
                <button onclick="GoogleAuth.closeAuthModal()" class="absolute top-4 right-4 text-gray-400 hover:text-gray-700 font-bold text-sm">✕</button>
                <div class="w-12 h-12 rounded-2xl bg-emerald-600/10 text-emerald-600 flex items-center justify-center text-xl mb-3">
                    <i class="fa-solid fa-wand-magic-sparkles"></i>
                </div>
                <h3 class="text-base font-extrabold text-gray-900 mb-1">
                    ${isEn ? 'Sign in with Google' : 'Faça login com sua conta Google'}
                </h3>
                <p class="text-xs text-gray-600 mb-4">
                    ${isEn 
                        ? `Connect your Google account to use <strong>${featureName}</strong> and sync your unified 4U credits. New accounts get <strong>10 free credits</strong> to use in any 4U app!` 
                        : `Conecte sua conta Google para utilizar o recurso <strong>${featureName}</strong> e sincronizar seus créditos unificados. Novos usuários ganham <strong>10 créditos gratuitos</strong> para usar em qualquer app da 4U!`}
                </p>
                <div class="space-y-2">
                    <button onclick="GoogleAuth.signIn()" class="w-full flex items-center justify-center gap-3 py-2.5 px-4 bg-emerald-600 hover:bg-emerald-700 text-white rounded-xl text-xs font-bold shadow-lg transition-all cursor-pointer">
                        <i class="fa-brands fa-google text-sm"></i>
                        <span>${isEn ? 'Sign in with Google' : 'Entrar com Conta Google'}</span>
                    </button>
                    <button onclick="GoogleAuth.closeAuthModal()" class="w-full py-2 text-center text-xs text-gray-500 hover:text-gray-700">
                        ${isEn ? 'Cancel' : 'Cancelar'}
                    </button>
                </div>
            </div>
        `;
        modal.classList.remove('hidden');
    },

    closeAuthModal() {
        const modal = document.getElementById('googleAuthPromptModal');
        if (modal) modal.classList.add('hidden');
    },

    // 9. MODAL DE APOIO & DOAÇÃO VOLUNTÁRIA (100% GRATUITO)
    openCreditsModal(type = 'support') {
        let modal = document.getElementById('creditsInfoModal');
        const isEn = this.getLang() === 'en';

        if (!modal) {
            modal = document.createElement('div');
            modal.id = 'creditsInfoModal';
            modal.className = 'fixed inset-0 z-50 flex items-center justify-center p-4 bg-black/70 backdrop-blur-sm select-none';
            document.body.appendChild(modal);
        }

        modal.innerHTML = `
            <div class="bg-white border border-gray-300 rounded-2xl p-6 max-w-md w-full shadow-2xl relative text-left">
                <button onclick="GoogleAuth.closeCreditsModal()" class="absolute top-4 right-4 text-gray-400 hover:text-gray-700 font-bold text-sm">✕</button>
                
                <div class="flex items-center gap-3 mb-4">
                    <div class="w-12 h-12 rounded-2xl bg-amber-500/10 text-amber-500 flex items-center justify-center text-xl">
                        ☕
                    </div>
                    <div>
                        <h3 class="text-base font-extrabold text-gray-900">
                            ${isEn ? 'Support / Donate — OfficeClone' : 'Apoiar / Doar — OfficeClone'}
                        </h3>
                        <p class="text-xs text-emerald-600 font-bold">
                            ${isEn ? '100% Free • Voluntary Support' : '100% Gratuito • Apoio Voluntário'}
                        </p>
                    </div>
                </div>

                <div class="bg-emerald-50 p-3.5 rounded-xl border border-emerald-200 mb-4 flex items-center justify-between">
                    <span class="text-xs text-emerald-800 font-semibold">${isEn ? 'Free AI Engines:' : 'IAs Gratuitas Ativas:'}</span>
                    <span class="text-xs font-extrabold text-emerald-700">⚡ Local + ☁️ Groq Cloud</span>
                </div>

                <p class="text-xs text-gray-600 mb-4 leading-relaxed">
                    ${isEn 
                        ? 'All editors and both AI engines (Fast Local + Groq Cloud) are completely free with zero credits required. If OfficeClone helps your daily work, consider a voluntary donation:' 
                        : 'Todos os editores e as duas IAs (IA Local Rápida e Groq Cloud) são 100% gratuitos, sem precisar de créditos. Se o OfficeClone ajuda você no dia a dia, considere apoiar o projeto:'}
                </p>

                <div class="space-y-2">
                    <a href="https://www.paypal.com/ncp/payment/L7YRCS984T33N" target="_blank" rel="noopener noreferrer" class="w-full flex items-center justify-center gap-2 py-2.5 px-4 bg-gradient-to-r from-amber-500 to-yellow-600 hover:from-amber-600 hover:to-yellow-700 text-white rounded-xl text-xs font-bold shadow-md transition-all">
                        <span>☕ ${isEn ? 'Make a Free Donation via PayPal' : 'Fazer Doação Livre via PayPal'}</span>
                    </a>
                    <a href="../word/" class="w-full flex items-center justify-center gap-2 py-2 px-4 bg-emerald-600 hover:bg-emerald-700 text-white rounded-xl text-xs font-bold transition-all">
                        <span>🇧🇷 ${isEn ? 'Support via PIX (OfficeClone)' : 'Apoiar via PIX (Portal OfficeClone)'}</span>
                    </a>
                    <button onclick="GoogleAuth.closeCreditsModal()" class="w-full py-2 text-center text-xs text-gray-500 hover:text-gray-700">
                        ${isEn ? 'Close' : 'Fechar'}
                    </button>
                </div>
            </div>
        `;
        modal.classList.remove('hidden');
    },

    closeCreditsModal() {
        const modal = document.getElementById('creditsInfoModal');
        if (modal) modal.classList.add('hidden');
    }
};

window.GoogleAuth = GoogleAuth;

// Auto-inicialização imediata quando o DOM estiver pronto
if (typeof document !== 'undefined') {
    if (document.readyState === 'loading') {
        document.addEventListener('DOMContentLoaded', () => {
            try { GoogleAuth.init(); } catch (e) { console.warn('[GoogleAuth] Auto-init:', e); }
        });
    } else {
        try { GoogleAuth.init(); } catch (e) { console.warn('[GoogleAuth] Auto-init:', e); }
    }
}
