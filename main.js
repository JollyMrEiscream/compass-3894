(() => {
  const field = document.querySelector(".logo-field");
  if (!field || window.matchMedia("(prefers-reduced-motion: reduce)").matches) return;

  let raf = 0;
  let targetX = 0;
  let targetY = 0;
  let currentX = 0;
  let currentY = 0;

  const onMove = (event) => {
    const { innerWidth: w, innerHeight: h } = window;
    targetX = ((event.clientX / w) - 0.5) * 24;
    targetY = ((event.clientY / h) - 0.5) * 18;
    if (!raf) raf = requestAnimationFrame(tick);
  };

  const tick = () => {
    currentX += (targetX - currentX) * 0.08;
    currentY += (targetY - currentY) * 0.08;
    field.style.translate = `${currentX}px ${currentY}px`;
    if (Math.abs(targetX - currentX) > 0.05 || Math.abs(targetY - currentY) > 0.05) {
      raf = requestAnimationFrame(tick);
    } else {
      raf = 0;
    }
  };

  window.addEventListener("pointermove", onMove, { passive: true });
})();
