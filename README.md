# Nexora Online Store

Beauty & kitchen e-commerce semester project by **Azaan Ali Shahid (FA23-BCS-014), BSCS 7th (A)**.

## What is included
- Professional storefront: hero, Beauty/Kitchen categories, search, filter, sort
- Exactly **10 products** (5 Beauty + 5 Kitchen), each with PKR rate, old price/discount, rating, stock, SKU and its own shareable link (`#product/<slug>`)
- Product detail view, wishlist, cart drawer with quantities, delivery rule (free over PKR 5,000, otherwise PKR 250), Cash on Delivery checkout and order confirmation
- Store dashboard summary, contact footer and newsletter form

## Honest note about WordPress
This live version is a self-contained demo store (HTML/CSS/JavaScript) so it can be opened and marked from one link without paid hosting. It is **not** hosted WordPress. The `wordpress/` folder contains a WooCommerce product CSV import file and step-by-step setup guide to recreate the same store in WordPress + WooCommerce. Cart/orders/newsletter are simulated in the browser (localStorage); no real payment is taken.

## Run locally
Open `index.html` in any browser, or serve the folder: `python3 -m http.server 8000`

## Product links
Each product link is the store URL plus `#product/<slug>`, e.g. `#product/vitamin-c-serum`, `#product/air-fryer-5l`.
