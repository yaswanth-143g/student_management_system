/* ============================================================
   main.js – Global JS for Nexus Placement Portal
   ============================================================ */

// ── Flash message auto-dismiss ───────────────────────────────
document.addEventListener('DOMContentLoaded', () => {
    const flashes = document.querySelectorAll('.flash');
    flashes.forEach(f => {
        setTimeout(() => {
            f.style.transition = 'opacity 0.5s, transform 0.5s';
            f.style.opacity = '0';
            f.style.transform = 'translateX(100%)';
            setTimeout(() => f.remove(), 500);
        }, 4500);
    });

    // ── Notification bell → scroll to notifications section ──
    const bell = document.getElementById('notif-bell');
    if (bell) {
        bell.addEventListener('click', (e) => {
            e.preventDefault();
            // If the student dashboard section function exists, navigate to notifications
            if (typeof showSection === 'function') {
                showSection('notifications', null);
                // Also mark active on sidebar
                document.querySelectorAll('.sidebar a').forEach(a => {
                    if (a.getAttribute('onclick') && a.getAttribute('onclick').includes('notifications')) {
                        a.classList.add('active');
                    } else {
                        a.classList.remove('active');
                    }
                });
            }
        });
    }

    // ── Active nav link highlight ─────────────────────────────
    const currentPath = window.location.pathname;
    document.querySelectorAll('nav .nav-links a').forEach(link => {
        if (link.href && link.href.includes(currentPath) && currentPath !== '/') {
            link.style.color = 'var(--accent-color)';
        }
    });

    // ── Smooth CGPA input validation ─────────────────────────
    const cgpaInput = document.getElementById('cgpa');
    if (cgpaInput) {
        cgpaInput.addEventListener('input', () => {
            const val = parseFloat(cgpaInput.value);
            if (val > 10) cgpaInput.value = 10;
            if (val < 0) cgpaInput.value = 0;
        });
    }
});
