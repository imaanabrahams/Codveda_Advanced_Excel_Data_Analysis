(function () {
  "use strict";

  var toggle = document.querySelector(".nav-toggle");
  var nav = document.getElementById("nav-links");
  if (toggle && nav) {
    toggle.addEventListener("click", function () {
      var open = nav.classList.toggle("open");
      toggle.setAttribute("aria-expanded", open ? "true" : "false");
    });
    nav.addEventListener("click", function (event) {
      if (event.target.tagName === "A") {
        nav.classList.remove("open");
        toggle.setAttribute("aria-expanded", "false");
      }
    });
  }

  var navAnchors = Array.prototype.slice.call(document.querySelectorAll('.nav-links a[href^="#"]'));
  var sections = navAnchors
    .map(function (a) { return document.querySelector(a.getAttribute("href")); })
    .filter(Boolean);
  if ("IntersectionObserver" in window && sections.length) {
    var observer = new IntersectionObserver(function (entries) {
      entries.forEach(function (entry) {
        if (!entry.isIntersecting) return;
        navAnchors.forEach(function (a) {
          a.classList.toggle("active", a.getAttribute("href") === "#" + entry.target.id);
        });
      });
    }, { rootMargin: "-25% 0px -65% 0px" });
    sections.forEach(function (s) { observer.observe(s); });
  }

  var filterButtons = Array.prototype.slice.call(document.querySelectorAll(".filter-btn"));
  var galleryItems = Array.prototype.slice.call(document.querySelectorAll("#gallery .chart-tile"));
  filterButtons.forEach(function (btn) {
    btn.addEventListener("click", function () {
      var filter = btn.getAttribute("data-filter");
      filterButtons.forEach(function (b) { b.classList.toggle("active", b === btn); });
      galleryItems.forEach(function (item) {
        var show = filter === "all" || item.getAttribute("data-topic") === filter;
        item.style.display = show ? "" : "none";
      });
    });
  });

  var lightbox = document.getElementById("lightbox");
  var boxImg = lightbox ? lightbox.querySelector("img") : null;
  var caption = lightbox ? lightbox.querySelector(".caption") : null;
  var currentList = [];
  var currentIndex = 0;

  function showAt(index) {
    if (!currentList.length) return;
    currentIndex = (index + currentList.length) % currentList.length;
    var img = currentList[currentIndex];
    boxImg.src = img.getAttribute("src");
    boxImg.alt = img.getAttribute("alt") || "";
    caption.textContent = img.getAttribute("data-caption") || img.getAttribute("alt") || "";
  }

  function openLightbox(img) {
    var visible = Array.prototype.slice.call(document.querySelectorAll("img[data-caption]"))
      .filter(function (el) {
        var tile = el.closest(".chart-tile");
        return !tile || tile.style.display !== "none";
      });
    currentList = visible;
    showAt(visible.indexOf(img));
    lightbox.classList.add("open");
    document.body.style.overflow = "hidden";
    lightbox.querySelector(".close").focus();
  }

  function closeLightbox() {
    lightbox.classList.remove("open");
    boxImg.src = "";
    document.body.style.overflow = "";
  }

  if (lightbox) {
    document.addEventListener("click", function (event) {
      var target = event.target;
      if (target.tagName === "IMG" && target.hasAttribute("data-caption")) {
        openLightbox(target);
      }
    });
    lightbox.querySelector(".close").addEventListener("click", closeLightbox);
    lightbox.querySelector(".prev").addEventListener("click", function () { showAt(currentIndex - 1); });
    lightbox.querySelector(".next").addEventListener("click", function () { showAt(currentIndex + 1); });
    lightbox.addEventListener("click", function (event) {
      if (event.target === lightbox) closeLightbox();
    });
    document.addEventListener("keydown", function (event) {
      if (!lightbox.classList.contains("open")) return;
      if (event.key === "Escape") closeLightbox();
      if (event.key === "ArrowLeft") showAt(currentIndex - 1);
      if (event.key === "ArrowRight") showAt(currentIndex + 1);
    });
  }
})();
