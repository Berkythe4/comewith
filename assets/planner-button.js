// Block Planner button — drop-in for any page that should open the planner.
//
//   <script src="https://comewith.org/assets/planner-button.js"></script>
//   <button data-cw-planner>Plan ↗</button>
//   <script>
//     window.addEventListener('cw-planner:changed', () => { /* reload your tasks */ });
//   </script>
//
// * Opens https://comewith.org/planner as a named pop-out (one window, reused).
// * Listens for the planner's "changed" message and re-dispatches it as a DOM
//   event. Messages are accepted ONLY from the planner's own origin; anything
//   else is ignored.
// * Override the planner origin with data-planner-origin on the script tag
//   (local testing only).
(function () {
  var me = document.currentScript;
  var ORIGIN = (me && me.dataset.plannerOrigin) || 'https://comewith.org';
  var FEATURES = 'width=520,height=860';
  function open(block) {
    var url = ORIGIN + '/planner' + (block ? '?block=' + encodeURIComponent(block) : '');
    var w = window.open(url, 'cw-planner', FEATURES);
    if (w) w.focus();
    return w;
  }
  document.addEventListener('click', function (e) {
    var b = e.target.closest && e.target.closest('[data-cw-planner]');
    if (!b) return;
    e.preventDefault();
    open(b.getAttribute('data-cw-planner') || '');
  });
  window.addEventListener('message', function (e) {
    if (e.origin !== ORIGIN) return;
    if (!e.data || e.data.type !== 'cw-planner:changed') return;
    window.dispatchEvent(new CustomEvent('cw-planner:changed', { detail: e.data }));
  });
  window.cwPlanner = { open: open, origin: ORIGIN };
})();
