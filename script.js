document.addEventListener('DOMContentLoaded', () => {
    const loginForm = document.getElementById('login-form');
    const loginSection = document.getElementById('login-section');
    const dashboardSection = document.getElementById('dashboard-section');
    const emailInput = document.getElementById('email-input');
    const displayRa = document.getElementById('display-ra');
    const profileRa = document.getElementById('student-ra');
    const logoutBtn = document.getElementById('logout-btn');
    const navLinks = document.querySelectorAll('.nav-links li');
    const contentSections = document.querySelectorAll('.content-section');
    const btnNovoAviso = document.getElementById('btn-novo-aviso');
    const postForm = document.getElementById('post-form');
    const btnCancelar = document.getElementById('btn-cancelar');
    const btnPostar = document.getElementById('btn-postar');
    const avisoText = document.getElementById('aviso-text');
    const muralFeed = document.getElementById('mural-feed');

    const btnMicrosoftLogin = document.getElementById('btn-microsoft-login');
    const profileName = document.getElementById('student-name');
    const profileUser = document.getElementById('student-user');

    // --- MSAL (Microsoft SSO) Configuration ---
    const msalConfig = {
        auth: {
            clientId: "COLOQUE_SEU_CLIENT_ID_AQUI", // Insira o Client ID do Azure AD aqui
            authority: "https://login.microsoftonline.com/common",
            redirectUri: window.location.origin + window.location.pathname
        }
    };

    let myMSALObj;
    if (typeof msal !== 'undefined') {
        myMSALObj = new msal.PublicClientApplication(msalConfig);
    }

    if (btnMicrosoftLogin && myMSALObj) {
        btnMicrosoftLogin.addEventListener('click', async () => {
            try {
                const loginResponse = await myMSALObj.loginPopup({
                    scopes: ["user.read"]
                });
                
                const account = loginResponse.account;
                
                // Atualizar dados no painel com informações da conta Microsoft
                if(profileName) profileName.textContent = account.name;
                if(profileUser) profileUser.textContent = account.username; // E-mail institucional
                
                displayRa.textContent = account.name.split(" ")[0]; // Nome curto no menu
                
                // Exibir Dashboard
                loginSection.classList.remove('active');
                dashboardSection.classList.add('active');
                
                document.body.style.opacity = 0;
                setTimeout(() => {
                    document.body.style.transition = 'opacity 0.5s ease';
                    document.body.style.opacity = 1;
                }, 50);
                
            } catch (error) {
                console.error("Erro no login Microsoft:", error);
                alert("Erro no login com Microsoft. Certifique-se de configurar o Client ID no script.js.");
            }
        });
    }

    // Role Logic
    const userRoleLabel = document.querySelector('.user-profile h4');
    const userProfileImg = document.querySelector('.user-profile img');
    const professorOnlyElements = document.querySelectorAll('.professor-only');

    function setupRole(email) {
        const isProf = email.toLowerCase().includes('professor');
        
        if (isProf) {
            if(userRoleLabel) userRoleLabel.textContent = 'Professor';
            if(userProfileImg) userProfileImg.src = `https://ui-avatars.com/api/?name=Professor&background=00a4ef&color=fff`;
            
            professorOnlyElements.forEach(el => {
                el.style.display = 'inline-block';
            });
        } else {
            if(userRoleLabel) userRoleLabel.textContent = 'Aluno';
            if(userProfileImg) userProfileImg.src = `https://ui-avatars.com/api/?name=Aluno&background=6366f1&color=fff`;
            
            professorOnlyElements.forEach(el => {
                el.style.display = 'none';
            });
        }
    }

    // Login Tradicional (E-mail e Senha)
    loginForm.addEventListener('submit', (e) => {
        e.preventDefault();
        const email = emailInput.value.trim();
        if(email) {
            setupRole(email);
            
            displayRa.textContent = email.split('@')[0]; // Usa parte do e-mail como nome
            if(profileUser) profileUser.textContent = email; // Preenche o usuário com o e-mail
            loginSection.classList.remove('active');
            dashboardSection.classList.add('active');
            
            // Add a small animation effect
            document.body.style.opacity = 0;
            setTimeout(() => {
                document.body.style.transition = 'opacity 0.5s ease';
                document.body.style.opacity = 1;
            }, 50);
        }
    });

    // Logout Logic
    logoutBtn.addEventListener('click', () => {
        dashboardSection.classList.remove('active');
        loginSection.classList.add('active');
        loginForm.reset();
    });

    // Navigation Logic
    navLinks.forEach(link => {
        link.addEventListener('click', () => {
            // Remove active class from all links
            navLinks.forEach(l => l.classList.remove('active'));
            // Add active class to clicked link
            link.classList.add('active');

            // Hide all sections
            contentSections.forEach(section => section.classList.remove('active'));
            
            // Show target section
            const targetId = link.getAttribute('data-target');
            document.getElementById(targetId).classList.add('active');
        });
    });

    // Mural Logic
    btnNovoAviso.addEventListener('click', () => {
        postForm.classList.remove('hidden');
        avisoText.focus();
    });

    btnCancelar.addEventListener('click', () => {
        postForm.classList.add('hidden');
        avisoText.value = '';
    });

    btnPostar.addEventListener('click', () => {
        const text = avisoText.value.trim();
        if (text) {
            const date = new Date();
            const timeString = `Hoje às ${date.getHours().toString().padStart(2, '0')}:${date.getMinutes().toString().padStart(2, '0')}`;
            
            const newPostHTML = `
                <div class="mural-post glass-panel" style="animation: fadeIn 0.5s ease-out;">
                    <div class="post-header">
                        <img src="https://ui-avatars.com/api/?name=Aluno&background=6366f1&color=fff" alt="Aluno">
                        <div>
                            <h5>Aluno (${displayRa.textContent})</h5>
                            <span>${timeString}</span>
                        </div>
                    </div>
                    <div class="post-content">
                        <p>${text.replace(/\n/g, '<br>')}</p>
                    </div>
                </div>
            `;
            
            muralFeed.insertAdjacentHTML('afterbegin', newPostHTML);
            postForm.classList.add('hidden');
            avisoText.value = '';
        }
    });

    // Activities Logic
    const btnNovaAtividade = document.getElementById('btn-nova-atividade');
    const atividadeForm = document.getElementById('atividade-form');
    const btnCancelarAtividade = document.getElementById('btn-cancelar-atividade');
    const btnPostarAtividade = document.getElementById('btn-postar-atividade');
    const atividadeTitulo = document.getElementById('atividade-titulo');
    const atividadeData = document.getElementById('atividade-data');
    const activitiesList = document.getElementById('activities-list');
    const noActivitiesMsg = document.getElementById('no-activities-msg');
    const pendingActivitiesCount = document.getElementById('pending-activities-count');
    
    let activityCount = 0;

    if (btnNovaAtividade) {
        btnNovaAtividade.addEventListener('click', () => {
            atividadeForm.classList.remove('hidden');
            atividadeTitulo.focus();
        });

        btnCancelarAtividade.addEventListener('click', () => {
            atividadeForm.classList.add('hidden');
            atividadeTitulo.value = '';
            atividadeData.value = '';
        });

        btnPostarAtividade.addEventListener('click', () => {
            const titulo = atividadeTitulo.value.trim();
            const dataRaw = atividadeData.value;
            
            if (titulo && dataRaw) {
                // Formatar data
                const partesData = dataRaw.split('-');
                const dataFormatada = `${partesData[2]}/${partesData[1]}/${partesData[0]}`;
                
                const newActivityHTML = `
                    <div class="activity-item" style="animation: fadeIn 0.5s ease-out;">
                        <div class="status pending"><i class="fas fa-circle"></i></div>
                        <div class="act-info">
                            <h4>${titulo}</h4>
                            <p>Entrega: ${dataFormatada}</p>
                        </div>
                        <button class="btn-sm">Entregar</button>
                    </div>
                `;
                
                if (noActivitiesMsg) {
                    noActivitiesMsg.style.display = 'none';
                }
                
                activitiesList.insertAdjacentHTML('afterbegin', newActivityHTML);
                
                // Atualiza o contador de atividades na dashboard
                activityCount++;
                if (pendingActivitiesCount) pendingActivitiesCount.textContent = activityCount;
                
                // Fechar e limpar form
                atividadeForm.classList.add('hidden');
                atividadeTitulo.value = '';
                atividadeData.value = '';
            } else {
                alert('Preencha o título e a data de entrega.');
            }
        });
    }

    // Course Details Logic
    const gradeCards = document.querySelectorAll('#courses .grade-card');
    const courseDetailsSection = document.getElementById('course-details');
    const btnVoltarNotas = document.getElementById('btn-voltar-notas');
    
    const detailCourseCode = document.getElementById('detail-course-code');
    const detailCourseName = document.getElementById('detail-course-name');
    const detailCourseProf = document.getElementById('detail-course-prof');

    gradeCards.forEach(card => {
        card.addEventListener('click', () => {
            const code = card.querySelector('.course-code').textContent;
            const name = card.querySelector('.course-name').textContent;
            const prof = card.querySelector('.professor-name').textContent;
            
            if(detailCourseCode) detailCourseCode.textContent = code;
            if(detailCourseName) detailCourseName.textContent = name;
            if(detailCourseProf) detailCourseProf.textContent = prof;
            
            // Ocultar todas as seções
            contentSections.forEach(section => section.classList.remove('active'));
            // Mostrar detalhes
            courseDetailsSection.classList.add('active');
        });
    });

    if (btnVoltarNotas) {
        btnVoltarNotas.addEventListener('click', () => {
            courseDetailsSection.classList.remove('active');
            document.getElementById('courses').classList.add('active');
        });
    }

    // Calendar Logic
    const monthNames = ["Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho", "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"];
    let currentMonth = new Date().getMonth(); // Começa no mês atual
    const currentYear = 2026;

    const btnPrevMonth = document.getElementById('btn-prev-month');
    const btnNextMonth = document.getElementById('btn-next-month');
    const calendarMonthYear = document.getElementById('calendar-month-year');
    const calendarDaysContainer = document.getElementById('calendar-days-container');
    const calendarEventMonthTitle = document.getElementById('calendar-event-month-title');
    const calendarEventsList = document.getElementById('calendar-events-list');

    const fatecEvents2026 = {
        1: [ // Fevereiro
            { start: 4, end: 4, title: 'Início das Aulas - 1º Semestre Letivo', type: 'info', color: '#00a4ef' },
            { start: 16, end: 18, title: 'Recesso e Feriado (Carnaval)', type: 'holiday', color: 'var(--text-muted)' }
        ],
        2: [ // Março
            { start: 23, end: 23, title: 'Prazo Final para Trancamento de Matrícula', type: 'warning', color: 'var(--warning)' }
        ],
        3: [ // Abril
            { start: 3, end: 3, title: 'Feriado (Paixão de Cristo)', type: 'holiday', color: 'var(--text-muted)' },
            { start: 13, end: 18, title: 'Período de Avaliações B1', type: 'exam', color: 'var(--danger)' },
            { start: 21, end: 21, title: 'Feriado (Tiradentes)', type: 'holiday', color: 'var(--text-muted)' }
        ],
        4: [ // Maio
            { start: 1, end: 1, title: 'Feriado (Dia do Trabalho)', type: 'holiday', color: 'var(--text-muted)' }
        ],
        5: [ // Junho
            { start: 4, end: 4, title: 'Feriado (Corpus Christi)', type: 'holiday', color: 'var(--text-muted)' },
            { start: 15, end: 20, title: 'Período de Avaliações B2', type: 'exam', color: 'var(--danger)' }
        ],
        6: [ // Julho
            { start: 1, end: 7, title: 'Período de Reavaliação (Exames Finais)', type: 'exam', color: 'var(--primary)' },
            { start: 9, end: 9, title: 'Feriado (Rev. Constitucionalista)', type: 'holiday', color: 'var(--text-muted)' },
            { start: 10, end: 10, title: 'Encerramento do 1º Semestre Letivo', type: 'success', color: 'var(--success)' }
        ],
        7: [ // Agosto
            { start: 3, end: 3, title: 'Início das Aulas - 2º Semestre Letivo', type: 'info', color: '#00a4ef' }
        ],
        8: [ // Setembro
            { start: 7, end: 7, title: 'Feriado (Independência do Brasil)', type: 'holiday', color: 'var(--text-muted)' },
            { start: 28, end: 30, title: 'Período de Avaliações B1 (Início)', type: 'exam', color: 'var(--danger)' }
        ],
        9: [ // Outubro
            { start: 1, end: 3, title: 'Período de Avaliações B1 (Fim)', type: 'exam', color: 'var(--danger)' },
            { start: 12, end: 12, title: 'Feriado (Nossa Sra. Aparecida)', type: 'holiday', color: 'var(--text-muted)' },
            { start: 28, end: 28, title: 'Dia do Funcionário Público', type: 'holiday', color: 'var(--text-muted)' }
        ],
        10: [ // Novembro
            { start: 2, end: 2, title: 'Feriado (Finados)', type: 'holiday', color: 'var(--text-muted)' },
            { start: 15, end: 15, title: 'Feriado (Proclamação da República)', type: 'holiday', color: 'var(--text-muted)' },
            { start: 20, end: 20, title: 'Feriado (Consciência Negra)', type: 'holiday', color: 'var(--text-muted)' },
            { start: 23, end: 28, title: 'Período de Avaliações B2', type: 'exam', color: 'var(--danger)' }
        ],
        11: [ // Dezembro
            { start: 7, end: 12, title: 'Período de Reavaliação (Exames Finais)', type: 'exam', color: 'var(--primary)' },
            { start: 18, end: 18, title: 'Encerramento do 2º Semestre Letivo', type: 'success', color: 'var(--success)' },
            { start: 25, end: 25, title: 'Feriado (Natal)', type: 'holiday', color: 'var(--text-muted)' }
        ]
    };

    function isEventDay(day, month) {
        if(!fatecEvents2026[month]) return null;
        for(let e of fatecEvents2026[month]) {
            if(day >= e.start && day <= e.end) return e;
        }
        return null;
    }

    function renderEventsList(month) {
        if (!calendarEventsList) return;
        calendarEventsList.innerHTML = '';
        const events = fatecEvents2026[month];
        
        if(!events || events.length === 0) {
            calendarEventsList.innerHTML = `<li style="color: var(--text-muted); border: none; padding-left: 0;">Nenhum evento letivo ou feriado neste mês.</li>`;
            return;
        }
        
        events.forEach(e => {
            const dateStr = e.start === e.end ? `${e.start.toString().padStart(2, '0')}` : `${e.start.toString().padStart(2, '0')} a ${e.end.toString().padStart(2, '0')}`;
            calendarEventsList.innerHTML += `
                <li style="border-left: 3px solid ${e.color}; padding-left: 10px; margin-bottom: 8px;">
                    <span class="date" style="display: inline-block; width: 65px;">${dateStr} ${monthNames[month].substring(0,3)}</span> 
                    ${e.type === 'exam' || e.type === 'success' || e.type === 'info' ? `<strong>${e.title}</strong>` : e.title}
                </li>
            `;
        });
    }

    function renderCalendar(month, year) {
        if (!calendarDaysContainer) return;
        
        calendarDaysContainer.innerHTML = '';
        calendarMonthYear.textContent = `${monthNames[month]} ${year}`;
        calendarEventMonthTitle.textContent = `${monthNames[month]} ${year}`;

        const firstDayIndex = new Date(year, month, 1).getDay();
        const daysInMonth = new Date(year, month + 1, 0).getDate();

        // Empty cells for offset
        for (let i = 0; i < firstDayIndex; i++) {
            calendarDaysContainer.innerHTML += `<div class="day empty"></div>`;
        }

        // Days
        for (let i = 1; i <= daysInMonth; i++) {
            const event = isEventDay(i, month);
            let classes = "day";
            let dot = "";
            
            // Highlight current day if testing in real-time, leaving static for prototype consistency
            if (month === new Date().getMonth() && i === new Date().getDate() && year === new Date().getFullYear()) {
                classes += " current";
            }

            if (event) {
                classes += " event";
                dot = `<span class="event-dot" style="background-color: ${event.color}"></span>`;
            }
            
            calendarDaysContainer.innerHTML += `<div class="${classes}">${i}${dot}</div>`;
        }
        
        renderEventsList(month);
    }

    if (btnPrevMonth && btnNextMonth) {
        btnPrevMonth.addEventListener('click', () => {
            currentMonth--;
            if(currentMonth < 0) currentMonth = 0; // Limitar navegação a 2026
            renderCalendar(currentMonth, currentYear);
        });

        btnNextMonth.addEventListener('click', () => {
            currentMonth++;
            if(currentMonth > 11) currentMonth = 11; // Limitar navegação a 2026
            renderCalendar(currentMonth, currentYear);
        });

        // Initialize calendar
        renderCalendar(currentMonth, currentYear);
    }

    // Teams Logic
    const teamsTabs = document.querySelectorAll('.teams-tab');
    const teamsPanes = document.querySelectorAll('.teams-pane');

    teamsTabs.forEach(tab => {
        tab.addEventListener('click', () => {
            // Remove active from all tabs and panes
            teamsTabs.forEach(t => t.classList.remove('active'));
            teamsPanes.forEach(p => p.classList.remove('active'));

            // Add active to clicked tab
            tab.classList.add('active');

            // Show target pane
            const targetId = tab.getAttribute('data-tab');
            const targetPane = document.getElementById(targetId);
            if(targetPane) {
                targetPane.classList.add('active');
            }
        });
    });
});
