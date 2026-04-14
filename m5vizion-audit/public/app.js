/* ═══════════════════════════════════════════════════════════════════════════
   M5 Vizion — Audit Generator · app.js
   ═══════════════════════════════════════════════════════════════════════════ */

'use strict';

// ─── Image upload previews ─────────────────────────────────────────────────
['logo', 'screenshot', 'pagespeed'].forEach(function(name) {
  const input   = document.getElementById(name);
  const preview = document.getElementById('preview-' + name);
  const img     = document.getElementById('img-' + name);
  const ui      = document.querySelector('[data-target="' + name + '"]');
  const zone    = document.getElementById('zone-' + name);

  if (!input) return;

  input.addEventListener('change', function() {
    const file = this.files[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = function(e) {
      img.src = e.target.result;
      preview.classList.remove('hidden');
      ui.classList.add('hidden');
      zone.style.border = '2px solid #B8860B';
    };
    reader.readAsDataURL(file);
  });
});

// ─── Remove buttons ────────────────────────────────────────────────────────
document.querySelectorAll('.remove-btn').forEach(function(btn) {
  btn.addEventListener('click', function(e) {
    e.preventDefault();
    e.stopPropagation();
    const name    = this.dataset.target;
    const input   = document.getElementById(name);
    const preview = document.getElementById('preview-' + name);
    const ui      = document.querySelector('[data-target="' + name + '"]');
    const zone    = document.getElementById('zone-' + name);

    input.value   = '';
    preview.classList.add('hidden');
    ui.classList.remove('hidden');
    zone.style.border = '';
  });
});

// ─── Radio cards: visual state ────────────────────────────────────────────
document.querySelectorAll('.radio-card').forEach(function(card) {
  const radio = card.querySelector('input[type="radio"]');
  radio.addEventListener('change', function() {
    document.querySelectorAll('.radio-card').forEach(function(c) {
      c.classList.remove('selected');
    });
    if (this.checked) card.classList.add('selected');
  });
});

// ─── Progress steps ───────────────────────────────────────────────────────
var STEPS = [
  { pct: 10, msg: 'Validation des données…' },
  { pct: 25, msg: 'Reformulation IA des freins…' },
  { pct: 45, msg: 'Génération du QR Code…' },
  { pct: 62, msg: 'Construction des slides…' },
  { pct: 78, msg: 'Mise en forme des visuels…' },
  { pct: 92, msg: 'Finalisation du fichier…' },
  { pct: 99, msg: 'Préparation du téléchargement…' }
];

var progressInterval = null;
var stepIndex = 0;

function startProgress() {
  var overlay  = document.getElementById('progressOverlay');
  var bar      = document.getElementById('progressBar');
  var stepEl   = document.getElementById('progressStep');

  overlay.classList.remove('hidden');
  stepIndex = 0;
  bar.style.width = '0%';
  stepEl.textContent = STEPS[0].msg;

  progressInterval = setInterval(function() {
    if (stepIndex < STEPS.length - 1) {
      stepIndex++;
      bar.style.width = STEPS[stepIndex].pct + '%';
      stepEl.textContent = STEPS[stepIndex].msg;
    }
  }, 1400);
}

function stopProgress(success) {
  clearInterval(progressInterval);
  var bar   = document.getElementById('progressBar');
  var step  = document.getElementById('progressStep');
  var title = document.getElementById('progressTitle');

  if (success) {
    bar.style.width = '100%';
    step.textContent  = 'Terminé !';
    title.textContent = 'Votre audit est prêt !';
  }
  setTimeout(function() {
    document.getElementById('progressOverlay').classList.add('hidden');
    bar.style.width = '0%';
    title.textContent = 'Génération en cours…';
  }, success ? 1000 : 400);
}

// ─── Toast ────────────────────────────────────────────────────────────────
function showToast(type, message) {
  var toast = document.getElementById(type + 'Toast');
  if (type === 'error') {
    document.getElementById('errorMsg').textContent = message || 'Une erreur est survenue.';
  }
  toast.classList.remove('hidden');
  requestAnimationFrame(function() {
    requestAnimationFrame(function() {
      toast.classList.add('visible');
    });
  });
  setTimeout(function() {
    toast.classList.remove('visible');
    setTimeout(function() { toast.classList.add('hidden'); }, 320);
  }, 4000);
}

// ─── Validate ─────────────────────────────────────────────────────────────
function validate(form) {
  var ok = true;
  form.querySelectorAll('[required]').forEach(function(el) {
    el.classList.remove('error');
    if (!el.value.trim()) {
      el.classList.add('error');
      ok = false;
    }
  });
  // Secteur radio
  if (!form.querySelector('[name="secteur"]:checked')) {
    form.querySelectorAll('[name="secteur"]').forEach(function(r) {
      r.closest('.radio-card').style.borderColor = '#DC2626';
    });
    ok = false;
  }
  return ok;
}

// ─── Form submit ──────────────────────────────────────────────────────────
document.getElementById('auditForm').addEventListener('submit', async function(e) {
  e.preventDefault();

  if (!validate(this)) {
    showToast('error', 'Veuillez remplir tous les champs obligatoires.');
    // Scroll to first error
    var first = this.querySelector('.error, [style*="DC2626"]');
    if (first) first.scrollIntoView({ behavior: 'smooth', block: 'center' });
    return;
  }

  var btn = document.getElementById('submitBtn');
  btn.disabled = true;

  startProgress();

  var formData = new FormData(this);

  try {
    var response = await fetch('/generate', {
      method: 'POST',
      body: formData
    });

    if (!response.ok) {
      var err = await response.json().catch(function() { return {}; });
      throw new Error(err.error || 'Erreur serveur (' + response.status + ')');
    }

    // Trigger download
    var blob = await response.blob();
    var boutique = (document.getElementById('boutique').value || 'boutique').replace(/[^a-zA-Z0-9]/g, '-');
    var filename = 'Audit-' + boutique + '-M5Vizion.pptx';

    var url = URL.createObjectURL(blob);
    var a   = document.createElement('a');
    a.href     = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);

    stopProgress(true);
    showToast('success');

  } catch (err) {
    console.error(err);
    stopProgress(false);
    showToast('error', err.message);
  } finally {
    btn.disabled = false;
  }
});

// ─── Remove error style on input ──────────────────────────────────────────
document.querySelectorAll('input, textarea').forEach(function(el) {
  el.addEventListener('input', function() {
    this.classList.remove('error');
  });
});
document.querySelectorAll('[name="secteur"]').forEach(function(r) {
  r.addEventListener('change', function() {
    document.querySelectorAll('[name="secteur"]').forEach(function(x) {
      x.closest('.radio-card').style.borderColor = '';
    });
  });
});
