const filters = document.querySelectorAll(".filter");
const projects = document.querySelectorAll(".project");
const emptyState = document.querySelector("#empty-state");
const year = document.querySelector("#year");

year.textContent = String(new Date().getFullYear());

filters.forEach((button) => {
  button.addEventListener("click", () => {
    const selected = button.dataset.filter;

    filters.forEach((item) => item.classList.toggle("is-active", item === button));

    let visibleCount = 0;
    projects.forEach((project) => {
      const matches = selected === "all" || project.dataset.category === selected;
      project.classList.toggle("is-hidden", !matches);
      if (matches) visibleCount += 1;
    });

    emptyState.hidden = visibleCount > 0;
  });
});
