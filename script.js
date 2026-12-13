const SAMPLE_IMAGE = "https://images.unsplash.com/photo-1602874801006-e26e3cdd5f9f?auto=format&fit=crop&w=900&q=85";
const WHATSAPP_PHONE = "5492215646612";

const state = {
  products: [],
  activeCategory: "Todos",
  searchQuery: "",
  cart: new Map(),
};

const grid = document.getElementById("catalogGrid");
const filters = document.getElementById("filters");
const counter = document.getElementById("counter");
const searchInput = document.getElementById("catalogSearch");
const toast = document.getElementById("toast");
const cartButton = document.getElementById("cartButton");
const cartCount = document.getElementById("cartCount");
const cartDialog = document.getElementById("cartDialog");
const cartItems = document.getElementById("cartItems");
const cartTotal = document.getElementById("cartTotal");
const closeCartButton = document.getElementById("closeCartButton");
const sendOrderButton = document.getElementById("sendOrderButton");

cartButton.addEventListener("click", () => cartDialog.showModal());
closeCartButton.addEventListener("click", () => cartDialog.close());
sendOrderButton.addEventListener("click", sendWhatsAppOrder);
searchInput.addEventListener("input", () => {
  state.searchQuery = searchInput.value;
  render();
});

function normalizeKey(value) {
  return String(value || "")
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .toLowerCase()
    .replace(/[^a-z0-9]/g, "");
}

function mapRow(row) {
  const mapped = {};
  Object.entries(row).forEach(([key, value]) => {
    mapped[normalizeKey(key)] = value;
  });

  return {
    name: mapped.nombre || mapped.name || mapped.producto || "Producto",
    category: mapped.categoria || mapped.category || "General",
    scent: mapped.fragancia || mapped.aroma || mapped.scent || "",
    description: mapped.descripcion || mapped.description || "",
    price: mapped.precio || mapped.price || mapped.precioporunidad || mapped.preciounitario || "",
    unitPrice: mapped.precioporunidad || mapped.preciounitario || mapped.unitprice || "",
    packSize: Number(mapped.unidadesporpack || mapped.packsize || 1) || 1,
    quantities: String(mapped.cantidades || mapped.presentaciones || "")
      .split(/[,;|]/)
      .map((quantity) => Number(quantity.trim()))
      .filter((quantity) => Number.isInteger(quantity) && quantity > 0),
    offerPrice: mapped.preciooferta || mapped.offerprice || "",
    offerMinimum: mapped.minimodeoferta || mapped.offerminimum || mapped.ofertadesdeunidades || "",
    image: mapped.imagen || mapped.image || "",
    color: /^#[0-9a-f]{6}$/i.test(String(mapped.color || "")) ? mapped.color : "",
    availability: mapped.disponibilidad || "",
    active: ["false", "0", "no", "inactivo"].includes(String(mapped.activo ?? "si").toLowerCase()) ? false : true,
    featured: ["true", "1", "si", "sí", "destacado"].includes(String(mapped.destacado ?? "no").toLowerCase()),
  };
}

function parseSheet(buffer) {
  if (!window.XLSX) {
    showToast("No pudo cargarse el lector de Excel");
    return;
  }

  const workbook = XLSX.read(buffer, { type: "array" });
  const sheetName = workbook.SheetNames.includes("Catalogo")
    ? "Catalogo"
    : workbook.SheetNames[0];
  const rows = XLSX.utils.sheet_to_json(workbook.Sheets[sheetName], { defval: "" });
  const products = rows.map(mapRow).filter((product) => product.active);

  if (!products.length) {
    showToast("No se encontraron productos activos");
    return;
  }

  state.products = products;
  state.activeCategory = "Todos";
  updateProductStructuredData(products);
  render();
}

async function loadCatalog() {
  try {
    const response = await fetch("./catalogo-imagenes.xlsx");
    if (!response.ok) throw new Error("No se encontró el Excel del catálogo");
    parseSheet(await response.arrayBuffer());
  } catch (error) {
    grid.innerHTML = '<div class="loading">No se pudo cargar el catálogo de sahumerios.</div>';
  }
}

function formatPrice(value) {
  if (value === "" || value === null || value === undefined) return "";
  const numeric = Number(String(value).replace(",", "."));
  if (!Number.isFinite(numeric)) return String(value);
  return new Intl.NumberFormat("es-AR", {
    style: "currency",
    currency: "ARS",
    maximumFractionDigits: 0,
  }).format(numeric);
}

function render() {
  const categories = ["Todos", ...new Set(state.products.map((product) => product.category).filter(Boolean))];

  filters.hidden = categories.length <= 2;
  filters.innerHTML = filters.hidden ? "" : categories.map((category) => `
    <button class="filter-button ${category === state.activeCategory ? "active" : ""}" data-category="${escapeHtml(category)}">
      ${escapeHtml(category)}
    </button>
  `).join("");

  filters.querySelectorAll("button").forEach((button) => {
    button.addEventListener("click", () => {
      state.activeCategory = button.dataset.category;
      render();
    });
  });

  const searchTerms = state.searchQuery
    .trim()
    .split(/\s+/)
    .map(normalizeKey)
    .filter(Boolean);
  const visible = state.products.filter((product) => {
    const matchesCategory = state.activeCategory === "Todos" || product.category === state.activeCategory;
    const searchableText = normalizeKey([
      product.name,
      product.scent,
      product.category,
      product.description,
      product.availability,
    ].join(" "));
    return matchesCategory && searchTerms.every((term) => searchableText.includes(term));
  });

  counter.textContent = `${visible.length} ${visible.length === 1 ? "producto" : "productos"}`;
  if (!visible.length) {
    grid.innerHTML = '<p class="empty-results">No encontramos productos. Probá con otro aroma o término.</p>';
    return;
  }

  grid.innerHTML = visible.map((product, index) => {
    const isIncense = Boolean(product.scent) && /sahumerios/i.test(product.category);
    const title = isIncense ? product.scent : product.name;

    return `
      <article class="card">
        <div class="card-image">
          <img src="${escapeAttribute(product.image || SAMPLE_IMAGE)}" alt="${escapeAttribute(`${product.name}${product.scent ? ` · ${product.scent}` : ""}`)}" loading="${index < 2 ? "eager" : "lazy"}" decoding="async" onerror="this.src='${SAMPLE_IMAGE}'" />
          ${product.featured ? '<span class="featured">Destacado</span>' : ""}
        </div>
        <div class="card-info">
          <span class="card-category">${escapeHtml(product.category)}</span>
          <h2 class="${isIncense ? "aroma-title" : ""}">${escapeHtml(title)}</h2>
          ${isIncense ? `<span class="product-subtitle">${escapeHtml(product.name)}</span>` : ""}
          ${product.color ? `<span class="scent-color" aria-label="Tono representativo"><span class="color-swatch" style="background-color:${escapeAttribute(product.color)}" aria-hidden="true"></span></span>` : ""}
          ${product.price !== "" ? `<span class="price">${escapeHtml(formatPrice(product.price))}${product.packSize > 1 ? ` · pack de ${product.packSize}` : product.unitPrice ? " por unidad" : ""}</span>` : ""}
          ${product.offerPrice !== "" ? `<span class="offer">Más de ${escapeHtml(product.offerMinimum || "50")} unidades · ${escapeHtml(formatPrice(product.offerPrice))} c/u</span>` : ""}
          ${product.availability ? `<span class="availability">${escapeHtml(product.availability)}</span>` : ""}
          ${product.description ? `<p class="card-description">${escapeHtml(product.description)}</p>` : ""}
          ${product.quantities.length && product.unitPrice !== "" ? `
            <label class="quantity-control">
              <span>Cantidad</span>
              <select class="quantity-select" aria-label="Cantidad de ${escapeAttribute(product.scent || product.name)}">
                ${product.quantities.map((quantity) => {
                  const price = formatPrice(quantity * Number(product.unitPrice));
                  const label = product.packSize > 1
                    ? `${quantity} ${quantity === 1 ? "pack" : "packs"} · ${quantity * product.packSize} unidades · ${price}`
                    : `${quantity} ${quantity === 1 ? "unidad" : "unidades"} · ${price}`;
                  return `<option value="${quantity}">${escapeHtml(label)}</option>`;
                }).join("")}
              </select>
            </label>
            <button class="add-to-cart" type="button" data-product-index="${state.products.indexOf(product)}">Agregar al carrito</button>
          ` : ""}
        </div>
      </article>
    `;
  }).join("");
  animateCards();

  grid.querySelectorAll(".add-to-cart").forEach((button) => {
    button.addEventListener("click", () => {
      const product = state.products[Number(button.dataset.productIndex)];
      const card = button.closest(".card");
      const quantity = Number(card.querySelector(".quantity-select").value);
      const key = product.scent || product.name;
      const existing = state.cart.get(key);
      state.cart.set(key, {
        key,
        label: product.scent || product.name,
        packSize: product.packSize,
        purchaseUnit: product.packSize > 1 ? "pack" : "unidad",
        unitPrice: Number(product.unitPrice),
        quantity: (existing?.quantity || 0) + quantity,
      });
      renderCart();
      const addedQuantity = product.packSize > 1
        ? `${quantity} ${quantity === 1 ? "pack" : "packs"} (${quantity * product.packSize} unidades)`
        : `${quantity} ${quantity === 1 ? "unidad" : "unidades"}`;
      showToast(`Se agregaron ${addedQuantity} de ${product.scent || product.name}`);
    });
  });
}

function updateProductStructuredData(products) {
  let script = document.getElementById("catalogStructuredData");
  if (!script) {
    script = document.createElement("script");
    script.id = "catalogStructuredData";
    script.type = "application/ld+json";
    document.head.append(script);
  }

  script.textContent = JSON.stringify({
    "@context": "https://schema.org",
    "@type": "ItemList",
    name: "Sahumerios, hornitos y conos para sahumar en La Plata",
    itemListElement: products.map((product, index) => ({
      "@type": "ListItem",
      position: index + 1,
      item: {
        "@type": "Product",
        name: `${product.name}${product.scent ? ` · ${product.scent}` : ""}`,
        description: product.description || `${product.name} en Cami Lunar, La Plata.`,
        image: new URL(product.image || SAMPLE_IMAGE, window.location.href).href,
        brand: { "@type": "Brand", name: "Cami Lunar" },
        category: product.category,
        offers: {
          "@type": "Offer",
          price: Number(product.unitPrice || product.price),
          priceCurrency: "ARS",
          eligibleQuantity: {
            "@type": "QuantitativeValue",
            minValue: product.quantities[0] || 1,
            unitText: product.packSize > 1 ? "packs" : "unidades",
          },
          ...(product.availability ? {} : { availability: "https://schema.org/InStock" }),
          eligibleRegion: { "@type": "City", name: "La Plata" },
        },
      },
    })),
  });
}

function prefersReducedMotion() {
  return window.matchMedia("(prefers-reduced-motion: reduce)").matches;
}

function animateHero() {
  if (!window.gsap || prefersReducedMotion()) return;

  window.gsap.fromTo(".hero-copy > *", { opacity: 0, y: 20 }, {
    opacity: 1,
    y: 0,
    duration: 0.75,
    stagger: 0.12,
    ease: "power2.out",
  });
  window.gsap.fromTo(".hero-note", { opacity: 0, x: 16 }, {
    opacity: 1,
    x: 0,
    duration: 0.7,
    delay: 0.25,
    ease: "power2.out",
  });
}

function animateCards() {
  if (!window.gsap || prefersReducedMotion()) return;

  window.gsap.fromTo(grid.querySelectorAll(".card"), { opacity: 0, y: 18 }, {
    opacity: 1,
    y: 0,
    duration: 0.5,
    stagger: 0.035,
    ease: "power2.out",
    clearProps: "transform,opacity",
  });
}

function renderCart() {
  const items = [...state.cart.values()];
  const itemCount = items.reduce((total, item) => total + item.quantity * item.packSize, 0);
  const total = items.reduce((sum, item) => sum + item.quantity * item.unitPrice, 0);
  cartCount.textContent = String(itemCount);
  cartItems.innerHTML = items.length
    ? items.map((item) => {
        const quantityUnit = item.purchaseUnit === "unidad"
          ? item.quantity === 1 ? "unidad" : "unidades"
          : `${item.purchaseUnit}${item.quantity === 1 ? "" : "s"}`;
        return `
          <article class="cart-item">
            <div>
              <h3>${escapeHtml(item.label)}</h3>
              <p>${item.quantity} ${quantityUnit}${item.packSize > 1 ? ` (${item.quantity * item.packSize} unidades)` : ""} × ${escapeHtml(formatPrice(item.unitPrice))}</p>
            </div>
            <strong>${escapeHtml(formatPrice(item.quantity * item.unitPrice))}</strong>
            <button class="remove-cart-item" type="button" data-remove-key="${escapeAttribute(item.key)}" aria-label="Quitar ${escapeAttribute(item.label)}">Quitar</button>
          </article>
        `;
      }).join("")
    : '<p class="cart-empty">Todavía no agregaste productos.</p>';
  cartTotal.textContent = `Total: ${formatPrice(total)}`;
  sendOrderButton.disabled = items.length === 0;
  if (window.gsap && !prefersReducedMotion()) {
    window.gsap.fromTo(cartCount, { scale: 1.35 }, { scale: 1, duration: 0.25, ease: "back.out(2)" });
  }

  cartItems.querySelectorAll(".remove-cart-item").forEach((button) => {
    button.addEventListener("click", () => {
      state.cart.delete(button.dataset.removeKey);
      renderCart();
    });
  });
}

function sendWhatsAppOrder() {
  const items = [...state.cart.values()];
  if (!items.length) return;

  const total = items.reduce((sum, item) => sum + item.quantity * item.unitPrice, 0);
  const lines = items.map((item) => {
    const quantity = item.packSize > 1
      ? `${item.quantity} ${item.purchaseUnit}${item.quantity === 1 ? "" : "s"} (${item.quantity * item.packSize} unidades)`
      : `${item.quantity} ${item.quantity === 1 ? "unidad" : "unidades"}`;
    return `- ${item.label}: ${quantity} × ${formatPrice(item.unitPrice)} = ${formatPrice(item.quantity * item.unitPrice)}`;
  });
  const message = `Hola, quiero hacer este pedido:\n${lines.join("\n")}\n\nTotal: ${formatPrice(total)}\n¿Me confirman disponibilidad?`;
  const url = `https://wa.me/${WHATSAPP_PHONE}?text=${encodeURIComponent(message)}`;
  window.open(url, "_blank", "noopener,noreferrer");
  cartDialog.close();
}

function escapeHtml(value) {
  return String(value)
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;");
}

function escapeAttribute(value) {
  return escapeHtml(value).replaceAll("'", "&#39;");
}

let toastTimer;
function showToast(message) {
  toast.textContent = message;
  toast.classList.add("visible");
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => toast.classList.remove("visible"), 3000);
}

animateHero();
loadCatalog();
