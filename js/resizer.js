(() => {
    const resizer = document.querySelector("#sheet-resizer");
    const sheetParent = document.querySelector(".sheet-parent");
    const sheetOrganizer = document.querySelector("#sheet-organizer");

    if (!resizer || !sheetParent || !sheetOrganizer) {
        return;
    }

    const MIN_VW = 0;
    const DEFAULT_VW = 40;
    let isDragging = false;

    function clampWidthVw(widthPx, parentWidth) {
        if (!parentWidth || !window.innerWidth) {
            return DEFAULT_VW;
        }
        const minPx = (MIN_VW / 100) * window.innerWidth;
        const maxPx = parentWidth - minPx - resizer.offsetWidth;
        const clampedPx = Math.min(Math.max(widthPx, minPx), Math.max(minPx, maxPx));
        return (clampedPx / window.innerWidth) * 100;
    }

    function setOrganizerWidthVw(vw) {
        sheetOrganizer.style = `width: ${vw.toFixed(3)}vw !important;`;
    }

    function onPointerMove(event) {
        if (!isDragging) return;
        const parentRect = sheetParent.getBoundingClientRect();
        const newOrganizerWidthPx = parentRect.right - event.clientX - resizer.offsetWidth / 2;
        setOrganizerWidthVw(clampWidthVw(newOrganizerWidthPx, parentRect.width));
    }

    function stopDragging() {
        if (!isDragging) return;
        isDragging = false;
        resizer.classList.remove("dragging");
        document.body.classList.remove("resizing-panels");
        window.removeEventListener("pointermove", onPointerMove);
        window.removeEventListener("pointerup", stopDragging);
        window.removeEventListener("pointercancel", stopDragging);
    }

    resizer.addEventListener("pointerdown", (event) => {
        if (event.button !== 0 && event.pointerType === "mouse") return;
        event.preventDefault();
        isDragging = true;
        resizer.classList.add("dragging");
        document.body.classList.add("resizing-panels");
        window.addEventListener("pointermove", onPointerMove);
        window.addEventListener("pointerup", stopDragging);
        window.addEventListener("pointercancel", stopDragging);
    });

    resizer.addEventListener("dblclick", () => {
        setOrganizerWidthVw(DEFAULT_VW);
    });

    resizer.addEventListener("keydown", (event) => {
        if (event.key !== "ArrowLeft" && event.key !== "ArrowRight") return;
        event.preventDefault();
        const stepPx = event.shiftKey ? 40 : 16;
        const delta = event.key === "ArrowLeft" ? stepPx : -stepPx;
        const parentRect = sheetParent.getBoundingClientRect();
        const currentWidthPx = sheetOrganizer.getBoundingClientRect().width;
        setOrganizerWidthVw(clampWidthVw(currentWidthPx + delta, parentRect.width));
    });
})();
