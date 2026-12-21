// =====================================================================
// NOVO (21/12/2026): card "Meu espelho de ponto" na tela inicial do painel.
// Abre o repositório separado Espelho-Ponto (cada colaborador entra com matrícula e senha e vê só o dele).
// No index.html: <script src="espelho_card.js?v=1"></script> (depois do tela_inicial.js)
// =====================================================================
(function(){
  function por(){
    const grade = document.querySelector('#tiConteudo .ti-grade');
    if(!grade || grade.querySelector('.ti-card[data-espelho]')) return;
    const b = document.createElement('button');
    b.type = 'button'; b.className = 'ti-card'; b.dataset.espelho = '1';
    b.innerHTML = '<span class="ti-icone">🕒</span><span class="ti-nome">Meu espelho de ponto</span><span class="ti-desc">Matrícula e senha · só o seu</span>';
    b.onclick = () => { window.open('https://engemon-painel.github.io/Espelho-Ponto/', '_blank'); };
    grade.appendChild(b);
  }
  function iniciar(){
    por();
    const alvo = document.getElementById('tiConteudo');
    if(alvo) new MutationObserver(por).observe(alvo, { childList: true, subtree: true });
  }
  if(document.readyState === 'loading') document.addEventListener('DOMContentLoaded', iniciar); else iniciar();
})();
