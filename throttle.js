'use strict';

/**
 * Limite de requisições do SharePoint Online.
 * Usado pelo content script (API) e pela tela (download de arquivos).
 *
 * Chamadas feitas durante o bloqueio continuam contando para o limite, então
 * ninguém aqui repete por conta própria: quem chama para e espera.
 */
const Throttle = (() => {
  const STATUSES = new Set([429, 503]);
  const PAGE = '/_layouts/15/throttle.htm'; // página para onde o SharePoint pode redirecionar

  class ThrottledError extends Error {
    /** retryAfterSeconds: espera pedida pelo SharePoint, ou null se não informada. */
    constructor(retryAfterSeconds = null) {
      super('O SharePoint limitou temporariamente as requisições da sua conta. ' +
        (retryAfterSeconds
          ? `Ele pediu para esperar ${retryAfterSeconds} segundo(s).`
          : 'Pare por alguns minutos e só continue quando a pasta abrir normalmente no navegador.'));
      this.name = 'ThrottledError';
      this.retryAfterSeconds = retryAfterSeconds;
    }
  }

  function assertNotThrottled(response) {
    const redirected = (response.url || '').toLowerCase().includes(PAGE);
    if (!redirected && !STATUSES.has(response.status)) return;
    const seconds = parseInt(response.headers.get('Retry-After'), 10);
    throw new ThrottledError(seconds > 0 ? seconds : null);
  }

  return { ThrottledError, assertNotThrottled };
})();
