(function () {
  "use strict";

  var data = window.LCA_DATA;
  var root = document.documentElement;
  var STORAGE = "lca-lang";

  var T = {
    es: {
      title: "LCA — Simulador de Arquitectura de Computadoras · UCB SIS-131",
      pending: "PENDIENTE",
      photo: "Foto formal",
      role: "Rol en el equipo",
      bio: "Biografía",
      photoOf: "Foto de ",
      theory: "Video teórico",
      practice: "Video práctico",
      noVideo: "Enlace del video",
      pair: "Par ",
      watch: "Ver video",
      slides: "Ver diapositivas",
      noSlides: "Diapositivas"
    },
    en: {
      title: "LCA — Computer Architecture Simulator · UCB SIS-131",
      pending: "PENDING",
      photo: "Formal photo",
      role: "Team role",
      bio: "Biography",
      photoOf: "Photo of ",
      theory: "Theory video",
      practice: "Practice video",
      noVideo: "Video link",
      pair: "Pair ",
      watch: "Watch video",
      slides: "View slides",
      noSlides: "Slides"
    }
  };

  function el(tag, attrs, children) {
    var node = document.createElement(tag);
    Object.keys(attrs || {}).forEach(function (key) {
      if (key === "text") node.textContent = attrs[key];
      else node.setAttribute(key, attrs[key]);
    });
    (children || []).forEach(function (child) { node.appendChild(child); });
    return node;
  }

  function pending(lang, label, extraClass) {
    return el("div", { class: "pending " + (extraClass || "") }, [
      el("span", { class: "badge", text: T[lang].pending }),
      el("span", { text: label })
    ]);
  }

  function renderTeam(lang) {
    var box = document.getElementById("team-list");
    box.textContent = "";
    data.team.forEach(function (person) {
      var t = T[lang];
      var photo = person.photo
        ? el("img", { class: "photo", src: person.photo, alt: t.photoOf + person.name })
        : pending(lang, t.photo, "photo");
      var role = person.role[lang]
        ? el("p", { class: "role", text: person.role[lang] })
        : pending(lang, t.role);
      var bio = person.bio[lang]
        ? el("p", { text: person.bio[lang] })
        : pending(lang, t.bio);
      box.appendChild(el("article", { class: "card member" }, [
        photo,
        el("div", { class: "member-body" }, [
          el("h3", { text: person.name }),
          el("a", { href: "https://github.com/" + person.github, text: "@" + person.github }),
          role,
          bio
        ])
      ]));
    });
  }

  function youtubeId(value) {
    var match = value.match(/(?:youtu\.be\/|[?&]v=|\/embed\/|\/shorts\/|\/live\/)([\w-]{11})/);
    if (match) return match[1];
    return /^[\w-]{11}$/.test(value) ? value : null;
  }

  function videoSlot(lang, pairTitle, kind, value) {
    var t = T[lang];
    var label = t[kind];
    var body;
    var id = value ? youtubeId(value) : null;
    if (id) {
      body = el("iframe", {
        src: "https://www.youtube-nocookie.com/embed/" + id +
          "?cc_load_policy=1&cc_lang_pref=" + lang + "&hl=" + lang,
        title: pairTitle + " — " + label,
        loading: "lazy",
        allow: "encrypted-media; picture-in-picture; fullscreen",
        referrerpolicy: "strict-origin-when-cross-origin"
      });
    } else if (value) {
      body = el("a", { class: "video-link", href: value, text: t.watch });
    } else {
      body = pending(lang, t.noVideo);
    }
    return el("div", { class: "video" }, [
      el("div", { class: "frame" }, [body]),
      el("p", {}, [
        el("span", { text: label }),
        el("span", { class: "cc", text: "CC" })
      ])
    ]);
  }

  function renderVideos(lang) {
    var box = document.getElementById("video-list");
    box.textContent = "";
    data.videoPairs.forEach(function (pair, index) {
      var title = pair.title[lang];
      box.appendChild(el("article", { class: "card pair" }, [
        el("h3", {}, [
          el("span", { class: "num", text: T[lang].pair + (index + 1) }),
          el("span", { text: title })
        ]),
        el("div", { class: "pair-grid" }, [
          videoSlot(lang, title, "theory", pair.theory),
          videoSlot(lang, title, "practice", pair.practice)
        ])
      ]));
    });
  }

  function renderSlides(lang) {
    var box = document.getElementById("slides-slot");
    box.textContent = "";
    box.appendChild(data.slides
      ? el("a", { class: "btn", href: data.slides, text: T[lang].slides })
      : pending(lang, T[lang].noSlides));
  }

  function setLang(lang) {
    root.lang = lang;
    document.title = T[lang].title;
    document.querySelectorAll("[data-alt-es]").forEach(function (img) {
      img.alt = img.getAttribute("data-alt-" + lang);
    });
    document.querySelectorAll("[data-href-es]").forEach(function (a) {
      a.href = a.getAttribute("data-href-" + lang);
    });
    document.querySelectorAll("[data-label-es]").forEach(function (node) {
      node.setAttribute("aria-label", node.getAttribute("data-label-" + lang));
    });
    document.querySelectorAll(".lang button").forEach(function (button) {
      button.setAttribute("aria-pressed", String(button.value === lang));
    });
    renderTeam(lang);
    renderVideos(lang);
    renderSlides(lang);
  }

  function initialLang() {
    var query = new URLSearchParams(location.search).get("lang");
    if (T.hasOwnProperty(query)) return query;
    try {
      var saved = localStorage.getItem(STORAGE);
      if (T.hasOwnProperty(saved)) return saved;
    } catch (e) { /* almacenamiento bloqueado / storage blocked */ }
    return "es";
  }

  document.querySelectorAll(".lang button").forEach(function (button) {
    button.addEventListener("click", function () {
      setLang(button.value);
      try { localStorage.setItem(STORAGE, button.value); } catch (e) { /* idem */ }
      var url = new URL(location.href);
      if (url.searchParams.has("lang")) {
        url.searchParams.set("lang", button.value);
        history.replaceState(null, "", url);
      }
    });
  });

  var menu = document.getElementById("menu");
  var nav = document.getElementById("nav");
  function closeMenu() {
    nav.classList.remove("open");
    menu.setAttribute("aria-expanded", "false");
  }
  menu.addEventListener("click", function () {
    var open = nav.classList.toggle("open");
    menu.setAttribute("aria-expanded", String(open));
  });
  nav.addEventListener("click", function (event) {
    if (event.target.closest("a")) closeMenu();
  });
  document.addEventListener("keydown", function (event) {
    if (event.key === "Escape") closeMenu();
  });

  // Ampliar capturas; sin <dialog> el enlace abre la imagen.
  var zoom = document.getElementById("zoom");
  if (zoom.showModal) {
    var zoomImg = zoom.querySelector("img");
    document.querySelectorAll("a.shot").forEach(function (link) {
      link.addEventListener("click", function (event) {
        if (event.ctrlKey || event.metaKey || event.shiftKey) return;
        // En móvil la imagen sola permite ampliar con los dedos.
        if (window.matchMedia("(max-width: 680px)").matches) return;
        event.preventDefault();
        zoomImg.src = link.href;
        zoomImg.alt = link.querySelector("img").alt;
        zoom.showModal();
      });
    });
    zoom.addEventListener("click", function () { zoom.close(); });
  }

  setLang(initialLang());
})();
