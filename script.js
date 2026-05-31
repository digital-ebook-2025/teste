var gk_isXlsx = false;
var gk_xlsxFileLookup = {};
var gk_fileData = {};

function filledCell(cell) {
    return cell !== '' && cell != null;
}

function loadFileData(filename) {
    if (gk_isXlsx && gk_xlsxFileLookup[filename]) {
        try {
            var workbook = XLSX.read(gk_fileData[filename], { type: 'base64' });
            var firstSheetName = workbook.SheetNames[0];
            var worksheet = workbook.Sheets[firstSheetName];

            var jsonData = XLSX.utils.sheet_to_json(worksheet, { header: 1, blankrows: false, defval: '' });
            var filteredData = jsonData.filter(row => row.some(filledCell));

            var headerRowIndex = filteredData.findIndex((row, index) =>
                row.filter(filledCell).length >= filteredData[index + 1]?.filter(filledCell).length
            );
            if (headerRowIndex === -1 || headerRowIndex > 25) {
                headerRowIndex = 0;
            }

            var csv = XLSX.utils.aoa_to_sheet(filteredData.slice(headerRowIndex));
            csv = XLSX.utils.sheet_to_csv(csv, { header: 1 });
            return csv;
        } catch (e) {
            console.error(e);
            return "";
        }
    }
    return gk_fileData[filename] || "";
}

// Sticky header (keeps previous behavior if a header exists)
window.addEventListener('scroll', () => {
    var header = document.querySelector('header');
    if (!header) return;
    header.classList.toggle('sticky', window.scrollY > 100);
});

// Back to top visibility
var backToTop = document.querySelector('.back-to-top');
window.addEventListener('scroll', () => {
    if (!backToTop) return;
    backToTop.classList.toggle('visible', window.scrollY > 400);
});

// Global reveal system
const revealEls = document.querySelectorAll('.reveal');
const revealObserver = new IntersectionObserver((entries) => {
    entries.forEach(entry => {
        if (entry.isIntersecting) {
            entry.target.classList.add('visible');
        }
    });
}, { threshold: 0.12 });

revealEls.forEach(el => revealObserver.observe(el));

// FAQ accordion
function initFAQ() {
    const faq = document.querySelector('[data-faq]');
    if (!faq) return;

    const items = faq.querySelectorAll('.faq__item');

    items.forEach(item => {
        const btn = item.querySelector('.faq__q');
        const ans = item.querySelector('.faq__a');
        if (!btn || !ans) return;

        // Ensure collapsed state
        item.classList.remove('open');
        btn.setAttribute('aria-expanded', 'false');

        btn.addEventListener('click', () => {
            const isOpen = item.classList.contains('open');

            // close others (premium feel)
            items.forEach(other => {
                if (other === item) return;
                other.classList.remove('open');
                const otherBtn = other.querySelector('.faq__q');
                if (otherBtn) otherBtn.setAttribute('aria-expanded', 'false');
            });

            if (!isOpen) {
                item.classList.add('open');
                btn.setAttribute('aria-expanded', 'true');
            } else {
                item.classList.remove('open');
                btn.setAttribute('aria-expanded', 'false');
            }
        });
    });
}

initFAQ();

// Carousel auto-glide
function initCarousel() {
    const car = document.querySelector('[data-carousel]');
    if (!car) return;

    const track = car.querySelector('.carousel__track');
    if (!track) return;

    // Make sure animation restarts on visibility change
    document.addEventListener('visibilitychange', () => {
        if (document.hidden) return;
        track.style.animation = 'none';
        // Force reflow
        // eslint-disable-next-line no-unused-expressions
        track.offsetHeight;
        track.style.animation = '';
    });
}

initCarousel();

// Scroll cinematográfico do mockup (parallax + rotate + slight scale)
(function initHeroMockup() {
    const el = document.getElementById('heroMock');
    if (!el) return;

    let raf = null;
    const apply = () => {
        raf = null;
        const rect = el.getBoundingClientRect();
        const viewportH = window.innerHeight || 800;
        const centerY = rect.top + rect.height / 2;
        const t = (centerY - viewportH / 2) / viewportH; // -0.5..0.5-ish

        const scrollProgress = Math.min(1, Math.max(0, (window.scrollY) / (viewportH * 1.2)));

        const rotate = (-t * 10) + (scrollProgress * 4);
        const rotateX = (t * -6) + 3;
        const translateY = (scrollProgress * -24) + (t * 10);
        const translateX = (scrollProgress * 4) + (-t * 8);
        const scale = 1 + scrollProgress * 0.08;

        el.style.transform = `translate3d(${translateX.toFixed(2)}px, ${translateY.toFixed(2)}px, 0) rotate(${rotate.toFixed(2)}deg) rotateX(${rotateX.toFixed(2)}deg) scale(${scale.toFixed(3)})`;

        // linearly fade glow slightly
        const glow = el.querySelector('.hero__mockGlow');
        if (glow) glow.style.opacity = String(0.75 - scrollProgress * 0.35);
    };

    const onScroll = () => {
        if (raf) return;
        raf = window.requestAnimationFrame(apply);
    };

    window.addEventListener('scroll', onScroll, { passive: true });
    window.addEventListener('resize', onScroll);

    apply();
})();

// Timeline line growth (based on visibility)
(function initTimelineLine() {
    const timeline = document.getElementById('timeline');
    if (!timeline) return;

    const line = timeline.querySelector('.timeline__line');
    const items = timeline.querySelectorAll('.timeline__item');
    if (!line || items.length === 0) return;

    const update = () => {
        const r = timeline.getBoundingClientRect();
        const viewportH = window.innerHeight || 800;

        const start = viewportH * 0.2;
        const end = viewportH * 0.9;

        const progress = Math.min(1, Math.max(0, (start - r.top) / (r.height - (end - start))));

        // Apply scaleY to line
        line.style.transform = `translateX(-50%) scaleY(${(0.12 + progress * 0.88).toFixed(3)})`;
    };

    let raf = null;
    const onScroll = () => {
        if (raf) return;
        raf = window.requestAnimationFrame(() => {
            raf = null;
            update();
        });
    };

    window.addEventListener('scroll', onScroll, { passive: true });
    window.addEventListener('resize', onScroll);

    update();
})();

