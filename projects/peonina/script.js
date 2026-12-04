// Mobile menu. Everything else on the page is design only.
(function () {
  "use strict";
  var menu = document.getElementById("mobile-menu");
  var burger = document.querySelector(".Header-burger");
  function toggle(open) {
    menu.hidden = !open;
    menu.classList.toggle("Header-mobileOpen", open);
    document.body.classList.toggle("no-scroll", open);
    burger.setAttribute("aria-expanded", String(open));
  }
  burger.addEventListener("click", function () {
    toggle(true);
    menu.querySelector(".Header-close").focus();
  });
  menu.addEventListener("click", function (e) {
    if (e.target.closest("a, .Header-close")) toggle(false);
  });
  document.addEventListener("keydown", function (e) {
    if (e.key === "Escape" && !menu.hidden) {
      toggle(false);
      burger.focus();
    }
  });
})();
