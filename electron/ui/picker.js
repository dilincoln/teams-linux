const $ = (sel) => document.querySelector(sel);

function sourceButton({ id, name, image }) {
  const button = document.createElement("button");
  button.type = "button";
  button.className = "source";
  button.title = name;
  const preview = document.createElement("span");
  preview.className = "preview";
  if (image) {
    const img = document.createElement("img");
    img.src = image;
    img.alt = "";
    preview.append(img);
  }
  const label = document.createElement("span");
  label.className = "name";
  label.textContent = name;
  button.append(preview, label);
  button.addEventListener("click", () => window.picker.pick(id));
  return button;
}

window.picker.onSources((sources) => {
  $("#screens").replaceChildren(...sources.filter((s) => s.screen).map(sourceButton));
  $("#windows").replaceChildren(...sources.filter((s) => !s.screen).map(sourceButton));
  $(".source")?.focus();
});

$("#cancel").addEventListener("click", () => window.picker.pick(null));
document.addEventListener("keydown", (e) => {
  if (e.key === "Escape") window.picker.pick(null);
});
