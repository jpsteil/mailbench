"""Makes wide pictures in a received email fit the width of the reading pane. A click shows them in full size."""

from PySide6.QtWebEngineCore import QWebEngineScript

# Pictures narrower than this stay as they are: logos and icons next to text would shrink needlessly
MIN_WIDTH = 400

# Runs in its own world, as the scripts of emails are turned off. It changes the displayed page only.
# A percentage as the largest width lets the browser engine follow every change of the pane's width.
_SCRIPT = """
(() => {
    if (document.mailbenchFits) return;  // Runs several times for an email
    document.mailbenchFits = true;
    const fitted = new Map();  // Pictures and their largest width

    function fit(img) {
        if (fitted.has(img) || !img.naturalWidth || !img.offsetWidth) return;
        const style = img.computedStyleMap();
        const [width, limit] = [style.get('width'), style.get('max-width')];
        if (width.unit === 'percent' || limit.unit === 'percent') return;  // Follows the width already
        const box = getComputedStyle(img);
        const [w, h] = [parseFloat(box.width), parseFloat(box.height)];
        if (!(w >= MIN_WIDTH && h > 0)) return;
        fitted.set(img, limit.toString() === 'none' ? '100%' : `min(100%, ${limit})`);
        const set = (name, value) => img.style.setProperty(name, value, 'important');
        set('width', w + 'px');
        set('height', 'auto');
        set('min-width', '0');
        set('min-height', '0');
        set('max-height', 'none');
        set('aspect-ratio', `${w} / ${h}`);
        set('max-width', fitted.get(img));
    }

    const fitAll = () => document.querySelectorAll('img').forEach(fit);
    const isFull = img => img.style.getPropertyValue('max-width') === 'none';
    const isShrunk = img => parseFloat(getComputedStyle(img).width) < parseFloat(img.style.width) - 1;
    const canClick = img => fitted.has(img) && !img.closest('a[href]') && !img.useMap && (isFull(img) || isShrunk(img));

    function updateCursor(img) {
        if (!fitted.has(img)) return;
        if (canClick(img)) img.style.setProperty('cursor', isFull(img) ? 'zoom-out' : 'zoom-in', 'important');
        else img.style.removeProperty('cursor');
    }

    document.addEventListener('load', event => { if (event.target.tagName === 'IMG') fit(event.target); }, true);
    fitAll();
    document.addEventListener('toggle', fitAll, true);  // Pictures in folded messages have no size before
    document.addEventListener('mouseover', event => updateCursor(event.target));
    document.addEventListener('click', event => {
        const img = event.target;
        if (event.button !== 0 || !canClick(img)) return;
        // Keep the clicked spot under the mouse
        const before = img.getBoundingClientRect();
        const [x, y] = [(event.clientX - before.left) / before.width, (event.clientY - before.top) / before.height];
        img.style.setProperty('max-width', isFull(img) ? fitted.get(img) : 'none', 'important');
        const after = img.getBoundingClientRect();
        window.scrollBy(after.left + x * after.width - event.clientX, after.top + y * after.height - event.clientY);
        updateCursor(img);
    });
})();
"""


def fit_images(page):
    """Fit the pictures of every email that this page shows."""
    code = _SCRIPT.replace("MIN_WIDTH", str(MIN_WIDTH))

    def run(*_):
        page.runJavaScript(code, QWebEngineScript.ScriptWorldId.ApplicationWorld.value)

    # Scripts in page.scripts() don't run for every email, as the scripts of emails are turned off.
    # The end of loading can take long, as it waits for remote pictures
    page.loadProgress.connect(run)
    page.loadFinished.connect(run)
