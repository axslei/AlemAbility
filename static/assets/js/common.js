

let currentFontSize = 16;
let isHighContrast = false;

function speakText(text) {
    if (!window.speechSynthesis) return;

    window.speechSynthesis.cancel();
    
    const utterance = new SpeechSynthesisUtterance(text);
    utterance.lang = 'ru-RU';
    utterance.rate = 0.9;
    utterance.pitch = 1;
    
    window.speechSynthesis.speak(utterance);
}

function increaseFont() {
    currentFontSize = Math.min(currentFontSize + 2, 28);
    document.body.style.fontSize = currentFontSize + 'px';
    localStorage.setItem('fontSize', currentFontSize);
}

function decreaseFont() {
    currentFontSize = Math.max(currentFontSize - 2, 12);
    document.body.style.fontSize = currentFontSize + 'px';
    localStorage.setItem('fontSize', currentFontSize);
}

function toggleContrast() {
    isHighContrast = !isHighContrast;
  
    document.body.classList.toggle('high-contrast', isHighContrast);
    localStorage.setItem('highContrast', isHighContrast);
}

function startVoiceNav() {
    const SpeechRecognition = window.SpeechRecognition || window.webkitSpeechRecognition;
    if (!SpeechRecognition) {
        alert("Ваш браузер не поддерживает голосовую навигацию");
        return;
    }
    
    speakText("Навигация активирована. Скажите: главная, соискателям или помощь");
    
    const recognition = new SpeechRecognition();
    recognition.lang = 'ru-RU';
    
    recognition.onresult = (event) => {
        const command = event.results[0][0].transcript.toLowerCase();
        if (command.includes('главная')) window.location.href = 'index.html';
        else if (command.includes('соискатель')) window.location.href = 'candidates.html';
        else if (command.includes('помощь')) speakText("Назовите страницу для перехода.");
    };
    recognition.start();
}


function loadPreferences() {
    const savedFont = localStorage.getItem('fontSize');
    if (savedFont) {
        currentFontSize = parseInt(savedFont);
        document.body.style.fontSize = currentFontSize + 'px';
    }
    
    const savedContrast = localStorage.getItem('highContrast');
    if (savedContrast === 'true') {
        isHighContrast = true;
        document.body.classList.add('high-contrast');
    }
}


document.addEventListener('DOMContentLoaded', () => {
    loadPreferences();
    
  
    document.querySelectorAll('.faq-question').forEach(q => {
        q.addEventListener('click', () => q.parentElement.classList.toggle('active'));
    });

 
    const observer = new IntersectionObserver((entries) => {
        entries.forEach(entry => {
            if (entry.isIntersecting) {
                entry.target.classList.add('animate');
                observer.unobserve(entry.target);
            }
        });
    }, { threshold: 0.1 });
    
    document.querySelectorAll('.card, .feature-card').forEach(el => observer.observe(el));
});