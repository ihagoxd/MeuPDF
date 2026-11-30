/* ============================================================
   Movimento: ajudantes para as animações da interface.

   - useFlip: quando a ordem dos itens de uma grade muda (arrastar,
     tirar, adicionar), os outros deslizam até o lugar novo em vez de
     pularem.
   - useSaida: dá tempo para uma janela fazer a animação de saída
     antes de sumir.
   - trocarComRevelar: troca o tema com um círculo que se abre a partir
     do botão clicado.

   Quem pediu menos movimento no sistema (acessibilidade) não vê nada disso.
   ============================================================ */
import { useLayoutEffect, useRef, useState } from './lib.js';

export const SUAVE = 'cubic-bezier(0.22, 1, 0.36, 1)';

export function menosMovimento() {
  try { return window.matchMedia('(prefers-reduced-motion: reduce)').matches; } catch (_) { return false; }
}

/**
 * Anima a troca de lugar dos filhos de uma grade (técnica FLIP).
 * @param {{current: HTMLElement|null}} container
 * @param {string} [seletor]  quais filhos acompanhar (precisam de data-id)
 */
export function useFlip(container, seletor = ':scope > [data-id]') {
  const antes = useRef(new Map());
  const primeira = useRef(true);
  useLayoutEffect(() => {
    const raiz = container.current;
    if (!raiz) return;
    const base = raiz.getBoundingClientRect();
    const agora = new Map();
    const itens = raiz.querySelectorAll(seletor);
    const animar = !primeira.current && !menosMovimento() && itens.length <= 400;
    for (const el of itens) {
      const id = el.getAttribute('data-id');
      if (!id || el.classList.contains('flutuando')) continue;
      const r = el.getBoundingClientRect();
      const pos = { x: r.left - base.left, y: r.top - base.top };
      agora.set(id, pos);
      if (!animar) continue;
      const velho = antes.current.get(id);
      if (!velho) continue; // item novo: a entrada é a animação do CSS
      const dx = velho.x - pos.x;
      const dy = velho.y - pos.y;
      if (Math.abs(dx) < 1 && Math.abs(dy) < 1) continue;
      el.animate([{ transform: `translate(${dx}px, ${dy}px)` }, { transform: 'none' }], { duration: 300, easing: SUAVE });
    }
    antes.current = agora;
    primeira.current = false;
  });
}

/**
 * Saída animada: fechar() liga "saindo" (a classe que faz a animação) e só
 * chama aoFechar quando ela termina.
 * @returns {[boolean, () => void]}
 */
export function useSaida(aoFechar, ms = 170) {
  const [saindo, setSaindo] = useState(false);
  const fechar = () => {
    if (saindo || !aoFechar) return;
    if (menosMovimento()) { aoFechar(); return; }
    setSaindo(true);
    setTimeout(aoFechar, ms);
  };
  return [saindo, fechar];
}

/**
 * Troca o tema com um círculo que se abre a partir do ponto clicado.
 * Sem suporte (navegador antigo) ou com menos movimento: troca direto.
 * @param {() => void} aplicar  muda o tema (de forma síncrona)
 * @param {MouseEvent} [evento]
 */
export function trocarComRevelar(aplicar, evento) {
  if (!document.startViewTransition || menosMovimento()) { aplicar(); return; }
  const x = evento && evento.clientX ? evento.clientX : innerWidth / 2;
  const y = evento && evento.clientY ? evento.clientY : innerHeight / 2;
  const raio = Math.hypot(Math.max(x, innerWidth - x), Math.max(y, innerHeight - y));
  const t = document.startViewTransition(aplicar);
  t.ready.then(() => {
    document.documentElement.animate(
      { clipPath: [`circle(0px at ${x}px ${y}px)`, `circle(${raio}px at ${x}px ${y}px)`] },
      { duration: 520, easing: SUAVE, pseudoElement: '::view-transition-new(root)' },
    );
  }).catch(() => {});
}
