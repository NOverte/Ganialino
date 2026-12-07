document.addEventListener("DOMContentLoaded", () => {
    // Запускаем тот же рабочий терминал, что используется на TerminalPage.
    window.MPM32Console.createConsole({
        connection: document.getElementById('homeConnection'),
        connectionText: document.getElementById('homeConnectionText'),
        connectionDetail: document.getElementById('homeConnectionDetail'),
        connectBtn: document.getElementById('homeConnectBtn'),
        baudSelect: document.getElementById('homeBaudSelect'),
        clearBtn: document.getElementById('homeClearBtn'),
        terminal: document.getElementById('homeTerminal'),
        output: document.getElementById('homeOutput'),
        form: document.getElementById('homeInputForm'),
        input: document.getElementById('homeCmd')
    });

    // Анимация увеличения при наведении для карточек (не для самой консоли).
    const interactiveCards = document.querySelectorAll(
        '.StudyMaterial, .capabilities, .action-btn, .feature-card'
    );

    interactiveCards.forEach(card => {
        card.addEventListener('mouseenter', () => {
            card.style.transform = 'scale(1.03)';
        });

        card.addEventListener('mouseleave', () => {
            card.style.transform = 'scale(1)';
        });
    });

    // Плавный переход к нужной секции по data-target
    const navCards = document.querySelectorAll('[data-target]');
    navCards.forEach(card => {
        card.addEventListener('click', () => {
            const targetSection = document.querySelector(card.getAttribute('data-target'));
            if (targetSection) {
                targetSection.scrollIntoView({ behavior: 'smooth' });
            }
        });
    });
});