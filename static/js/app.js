document.addEventListener("DOMContentLoaded", () => {
    const filterForm = document.querySelector("[data-auto-submit]");
    if (filterForm) {
        let timerId = null;
        filterForm.querySelectorAll("input[type='search']").forEach((input) => {
            input.addEventListener("input", () => {
                window.clearTimeout(timerId);
                timerId = window.setTimeout(() => filterForm.requestSubmit(), 350);
            });
        });
        filterForm.querySelectorAll("select").forEach((select) => {
            select.addEventListener("change", () => filterForm.requestSubmit());
        });
    }

    document.querySelectorAll("[data-href]").forEach((row) => {
        row.addEventListener("click", (event) => {
            if (event.target.closest("a, button, input, select, textarea, form, [data-stop-row-click]")) {
                return;
            }
            window.location.href = row.dataset.href;
        });
    });
});

