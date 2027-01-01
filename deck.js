const slides = [...document.querySelectorAll(".slide")];
const slideNow = document.querySelector("#slide-now");
const slideTotal = document.querySelector("#slide-total");
const prev = document.querySelector("#prev");
const next = document.querySelector("#next");

let index = 0;
slideTotal.textContent = String(slides.length);

function show(nextIndex) {
  index = (nextIndex + slides.length) % slides.length;
  slides.forEach((slide, slideIndex) => {
    slide.classList.toggle("is-active", slideIndex === index);
  });
  slideNow.textContent = String(index + 1);
  prev.disabled = false;
  next.disabled = false;
}

prev.addEventListener("click", () => show(index - 1));
next.addEventListener("click", () => show(index + 1));

document.addEventListener("keydown", (event) => {
  if (event.key === "ArrowRight" || event.key === " " || event.key === "PageDown") {
    event.preventDefault();
    show(index + 1);
  }

  if (event.key === "ArrowLeft" || event.key === "PageUp") {
    event.preventDefault();
    show(index - 1);
  }
});

show(0);
