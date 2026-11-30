/*
 * Se inyecta en la página de Streamlit dentro del APK.
 *  - Oculta todo lo que no es la app: barra/menú/toolbar de Streamlit, botón "Manage app",
 *    insignias de Streamlit Cloud, indicador "Running…".
 *  - Si la app de Streamlit Cloud está dormida, aprieta solo el botón para despertarla.
 *  - Informa al lado nativo en qué estado está la app para mostrar la pantalla de carga,
 *    la barra de progreso y el aviso de reconexión:
 *      sleeping | waking | loading | connecting | busy | idle
 */
(function gvBoot() {
  if (window.__gvInjected) return;
  window.__gvInjected = true;

  var isTop = window.top === window;

  var CSS = [
    'header[data-testid="stHeader"], [data-testid="stToolbar"], [data-testid="stToolbarActions"],',
    '[data-testid="stDecoration"], [data-testid="stStatusWidget"], #MainMenu, [data-testid="stMainMenu"],',
    '[data-testid="stAppDeployButton"], .stDeployButton, footer, [data-testid="manage-app-button"],',
    '[class*="viewerBadge"], [class*="_profileContainer"], [class*="_profilePreview"],',
    '[data-testid="appCreatorAvatar"], [class*="_terminalButton"],',
    '.st-key-anuncio_apk', /* anuncio «Descarga la app» del login: ya se está en la app */
    '{ display: none !important; visibility: hidden !important; }',
    '.gv-full { position: fixed !important; top: 0 !important; left: 0 !important;',
    '  width: 100vw !important; height: 100% !important; border: 0 !important;',
    '  margin: 0 !important; z-index: 2147483647 !important; background: #fff !important; }',
    'html, body { overscroll-behavior-y: none; }',
    '* { -webkit-tap-highlight-color: transparent; }'
  ].join('\n');

  function addStyle() {
    try {
      if (document.getElementById('gv-style')) return;
      var parent = document.head || document.documentElement;
      if (!parent) return;
      var st = document.createElement('style');
      st.id = 'gv-style';
      st.textContent = CSS;
      parent.appendChild(st);
    } catch (e) {}
  }

  function send(msg) {
    try {
      var n = window.GVNative || window.GVNativeJI;
      if (n && n.postMessage) n.postMessage(msg);
    } catch (e) {}
  }

  var last = '';
  function report(state) {
    if (state !== last) {
      last = state;
      send(state);
    }
  }

  function text(el) {
    return el ? String(el.textContent || '').trim().toLowerCase() : '';
  }

  var wakeClicked = 0;

  function tickTop() {
    var app = document.querySelector('iframe[title="streamlitApp"]') ||
              document.querySelector('iframe[src*="/~/+/"]');
    if (app) {
      if (!app.classList.contains('gv-full')) app.classList.add('gv-full');
      // Respaldo cuando no hay inyección al inicio de cada frame: se copia a sí mismo al iframe.
      try {
        var w = app.contentWindow;
        if (w && !w.__gvInjected && w.document && w.document.documentElement) {
          w.eval('(' + gvBoot.toString() + ')()');
        }
      } catch (e) {}
      return;
    }
    // Página de Streamlit Cloud sin la app (dormida o arrancando)
    var buttons = document.querySelectorAll('button');
    for (var i = 0; i < buttons.length; i++) {
      var t = text(buttons[i]);
      var tid = String(buttons[i].getAttribute('data-testid') || '');
      if (/back up|wake|get this app/.test(t) || tid.indexOf('wakeup') === 0) {
        if (Date.now() - wakeClicked > 15000) {
          wakeClicked = Date.now();
          buttons[i].click();
        }
        report('waking');
        return;
      }
    }
    var body = text(document.body);
    if (/gone to sleep|is asleep|asleep/.test(body)) report('sleeping');
    else if (/waking|spinning|booting|in the oven|starting|loading/.test(body)) report('waking');
  }

  function tickApp(root) {
    var sw = document.querySelector('[data-testid="stStatusWidget"]');
    var swText = text(sw);
    var connecting = /connect|conect/.test(swText) ||
                     !!document.querySelector('[data-testid="stConnectionStatus"]');
    var running = (swText.length > 0 && !connecting) ||
                  !!document.querySelector('[data-testid="stSpinner"]');
    var content = document.querySelector(
      '[data-testid="stMainBlockContainer"] [data-testid="stElementContainer"],' +
      '.block-container .element-container,' +
      '[data-testid="stMain"] [data-testid="stVerticalBlock"] > div');
    var skeleton = document.querySelector('[data-testid="stAppSkeleton"], [data-testid="stSkeleton"]');

    if (connecting) report('connecting');
    else if (!content || skeleton) report('loading');
    else if (running) report('busy');
    else report('idle');
  }

  function tick() {
    addStyle();
    var root = document.querySelector('[data-testid="stApp"], .stApp');
    if (root) tickApp(root);
    else if (isTop) tickTop();
  }

  addStyle();
  document.addEventListener('DOMContentLoaded', tick);
  setInterval(tick, 350);
})();
