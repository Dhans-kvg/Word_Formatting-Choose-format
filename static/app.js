// static/app.js
const form = document.getElementById('uploadForm');
const message = document.getElementById('message');
const submitBtn = document.getElementById('submitBtn');

// Button ripple on click
submitBtn.addEventListener('click', (e) => {
  const rect = submitBtn.getBoundingClientRect();
  const size = Math.max(rect.width, rect.height);
  const x = e.clientX - rect.left - size / 2;
  const y = e.clientY - rect.top - size / 2;

  const ripple = document.createElement('span');
  ripple.className = 'ripple';
  ripple.style.width = ripple.style.height = `${size}px`;
  ripple.style.left = `${x}px`;
  ripple.style.top = `${y}px`;
  submitBtn.appendChild(ripple);

  ripple.addEventListener('animationend', () => ripple.remove());
});

// Loading state helpers
function setLoading(isLoading, text = '') {
  if (isLoading) {
    submitBtn.disabled = true;
    submitBtn.classList.add('loading');
    submitBtn.setAttribute('aria-busy', 'true');
    message.classList.add('loading');
    message.innerHTML = '';
    const spinner = document.createElement('span');
    spinner.className = 'spinner';
    message.appendChild(spinner);
    const label = document.createElement('span');
    label.textContent = text || 'Uploading...';
    message.appendChild(label);
  } else {
    submitBtn.disabled = false;
    submitBtn.classList.remove('loading');
    submitBtn.removeAttribute('aria-busy');
    message.classList.remove('loading');
  }
}

form.addEventListener('submit', async (e) => {
  e.preventDefault();
  setLoading(true, 'Uploading...');

  const data = new FormData(e.currentTarget);

  try {
    const res = await fetch('/upload', { method: 'POST', body: data });
    let json;
    try {
      json = await res.json();
    } catch (parseErr) {
      setLoading(false);
      message.textContent = 'Server returned an unexpected response.';
      console.error(parseErr);
      return;
    }

    if (!res.ok) {
      setLoading(false);
      message.textContent = json.error || 'Upload failed.';
      return;
    }

    // Success UI
    setLoading(false);
    message.innerHTML = '';
    const ok = document.createElement('span');
    ok.textContent = json.message + ' ';
    message.appendChild(ok);

    const link = document.createElement('a');
    link.href = json.downloadPath;
    link.textContent = 'Download formatted file';
    link.download = '';
    message.appendChild(link);

  } catch (err) {
    setLoading(false);
    message.textContent = 'An unexpected error occurred.';
    console.error(err);
  }
});
