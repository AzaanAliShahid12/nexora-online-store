from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT

LIVE="https://azaanalishahid12.github.io/nexora-online-store/"
REPO="https://github.com/AzaanAliShahid12/nexora-online-store"
PRODUCTS=[
("NX-B01","Vitamin C Brightening Serum","Beauty",2499,3299,"vitamin-c-serum"),
("NX-B02","Hydrating Moisturizer Cream","Beauty",1899,2499,"hydrating-moisturizer"),
("NX-B03","Matte Lipstick Set (6 Shades)","Beauty",1499,2199,"matte-lipstick-set"),
("NX-B04","Argan Hair Repair Oil","Beauty",1299,1799,"argan-hair-oil"),
("NX-B05","Charcoal Detox Face Mask","Beauty",999,1399,"charcoal-face-mask"),
("NX-K01","Non-Stick Cookware Set (8 Pcs)","Kitchen",8999,12499,"nonstick-cookware-set"),
("NX-K02","Electric Kettle 1.8L Steel","Kitchen",3499,4599,"electric-kettle"),
("NX-K03","Digital Air Fryer 5L","Kitchen",12999,16999,"air-fryer-5l"),
("NX-K04","Chef Knife Set (6 Pcs + Block)","Kitchen",2999,3999,"chef-knife-set"),
("NX-K05","Glass Storage Jars Set (12 Pcs)","Kitchen",2199,2999,"glass-storage-jars"),
]
d=Document()
for s in d.sections: s.top_margin=s.bottom_margin=Inches(.7); s.left_margin=s.right_margin=Inches(.8)
st=d.styles['Normal']; st.font.name='Calibri'; st.font.size=Pt(11.5)

def center(t,size=14,bold=False,color=None):
    p=d.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER
    r=p.add_run(t); r.font.size=Pt(size); r.bold=bold
    if color: r.font.color.rgb=RGBColor.from_string(color)
    return p
def h(t,level=1):
    p=d.add_heading(t,level=level)
    for r in p.runs: r.font.color.rgb=RGBColor.from_string("AD1457")
    return p
def para(t): return d.add_paragraph(t)
def bullets(items):
    for i in items: d.add_paragraph(i,style='List Bullet')
def table(headers,rows):
    t=d.add_table(rows=1,cols=len(headers)); t.style='Light Grid Accent 1'; t.alignment=WD_TABLE_ALIGNMENT.CENTER
    for i,x in enumerate(headers):
        c=t.rows[0].cells[i]; c.text=x
        for p in c.paragraphs:
            for r in p.runs: r.bold=True
    for row in rows:
        cells=t.add_row().cells
        for i,x in enumerate(row): cells[i].text=str(x)
    d.add_paragraph()
    return t

# Cover
center("COMSATS University Islamabad",16,True,"2B1035")
center("Vehari Campus",13)
d.add_paragraph()
center("SEMESTER PROJECT REPORT",13,True,"AD1457")
center("Nexora Online Store",30,True,"2B1035")
center("Beauty & Kitchen Products E-Commerce Website",15)
d.add_paragraph()
center("Submitted by",12,True)
center("M Hanif",16,True)
center("Reg# SP23-BCS-002",14,True)
d.add_paragraph()
center("Login Link: "+LIVE+"login.html",11,True)
center("Demo Login: hanif@nexora.pk / Hanif@123",11)
center("Admin Login: admin@nexora.pk / Admin@123",11)
center("Live Store: "+LIVE,11)
center("GitHub: "+REPO,11)
d.add_page_break()

h("Abstract")
para("Nexora Online Store is an e-commerce website for beauty and kitchen products, developed as a semester project. "
"The store opens with a login page (demo accounts are given on the cover page); after login the customer reaches the shop. "
"The store lists exactly 10 products — five beauty products and five kitchen products — each with a clear rate in Pakistani Rupees (PKR), "
"discount, rating, stock and its own shareable product link. Customers can search, filter by category, sort by price or rating, "
"view product details and reviews, use a complete cart (quantity control, coupons, save-for-later), checkout with Cash on Delivery, Card, JazzCash or EasyPaisa (simulated), and track or cancel orders. An admin panel manages products, inventory and order status. "
"The project was planned for WordPress with the WooCommerce plugin; a WooCommerce product import file and complete setup guide are "
"included so the same store can be recreated in WordPress. For class demonstration and marking, a live demo version of the storefront "
"is published at the link on the cover page.")
para("Keywords: e-commerce, WordPress, WooCommerce, online store, beauty products, kitchen products, Cash on Delivery.")

h("1. Introduction")
para("Online shopping has become a normal part of daily life in Pakistan. Customers compare prices on mobile phones and prefer "
"Cash on Delivery because it removes the risk of paying in advance. Nexora Online Store focuses on two high-demand departments — "
"beauty and kitchen — instead of selling everything, which keeps the catalogue small, clear and easy to manage for a semester project.")
para("The store presents a professional home page with a hero section, category cards, product grid, store dashboard summary, "
"contact footer and newsletter. Every product has a rate, an old price showing the discount, and a direct link that can be shared "
"with a customer or teacher.")

h("2. Objectives")
bullets(["Build a professional and attractive online store for beauty and kitchen products.",
"List exactly 10 products (5 beauty + 5 kitchen) with rates in PKR and individual product links.",
"Provide search, category filter and sorting so products are easy to find.",
"Implement complete cart operation: quantity selector, increase/decrease/remove/clear, save-for-later, coupons, delivery rule and grand total.",
"Implement checkout validation, four payment methods, order confirmation, history, tracking, cancellation and reorder.",
"Provide register/profile, product reviews, related and recently viewed products, FAQ/policies and an admin panel (product CRUD, inventory, order status).",
"Prepare the store for WordPress + WooCommerce with an importable product file and setup guide.",
"Publish a live demo link so the teacher can open and check the store without installation."])

h("3. Scope")
para("In scope: login/register, home page, two categories, 10 products with detail/reviews/related items, search/filter/sort, wishlist, "
"complete cart with coupons (NEXORA10, BEAUTY15, KITCHEN20) and save-for-later, delivery rule (free at PKR 5,000+ after discount, otherwise PKR 250), "
"checkout with validation and four payment methods, order history/tracking/cancel/reorder, profile, admin panel, FAQ/policies, contact and newsletter.")
para("Out of scope for this semester version: real online card payments, courier integration, public customer registration, "
"and a live WordPress hosting account. These are listed under Future Work. Cart, order and account data in the live demo are stored in the "
"browser (localStorage) for demonstration; no real payment is taken.")

h("4. Requirements")
h("4.1 Functional Requirements",2)
table(["ID","Requirement","Status"],[
["FR-1","Customer can view 10 products with name, description, rate, discount, rating and stock","Done"],
["FR-2","Customer can filter products by Beauty / Kitchen category","Done"],
["FR-3","Customer can search products by keyword","Done"],
["FR-4","Customer can sort by price (low-high, high-low) and rating","Done"],
["FR-5","Each product has a shareable link and a detail view","Done"],
["FR-6","Customer can add/remove wishlist items","Done"],
["FR-7","Customer can add to cart and change quantities","Done"],
["FR-8","Checkout form collects name, phone, city and address (Cash on Delivery)","Done"],
["FR-9","Order confirmation shows order number, items and total payable","Done"],
["FR-10","Products can be imported into WooCommerce from CSV","Done (file included)"],
["FR-11","Login page opens first; valid demo login reaches store, wrong password is rejected, logout returns to login","Done"],
["FR-12","Complete cart: quantity selector, increase/decrease/remove/clear, save-for-later, stock limit validation","Done"],
["FR-13","Coupons NEXORA10 (10% cart), BEAUTY15 (15% beauty), KITCHEN20 (20% kitchen); subtotal, discount, delivery, grand total","Done"],
["FR-14","Checkout validation (name, 03-phone, email, city, address) and COD/Card/JazzCash/EasyPaisa simulated payments","Done"],
["FR-15","Order confirmation, history, tracking (Placed-Confirmed-Shipped-Delivered), cancel with stock restore, reorder","Done"],
["FR-16","Register new account and edit profile (name, phone, city, address)","Done"],
["FR-17","Add product reviews; related products and recently viewed sections","Done"],
["FR-18","Admin panel: add/edit/delete products, inventory, revenue, order status management","Done"],
["FR-19","FAQ/policies, contact form, newsletter and toast notifications","Done"]])
h("4.2 Non-Functional Requirements",2)
bullets(["Usability: clear PKR rates, large buttons, mobile-responsive layout.",
"Performance: single lightweight page, opens quickly on mobile data.",
"Reliability: cart and wishlist survive page refresh through browser storage.",
"Maintainability: product data is kept in one list, so rates/stock are easy to update.",
"Honesty: simulated parts (payment, orders) are labelled as demo in the report and README."])

h("5. Tools and Technology")
table(["Layer","Technology","Purpose"],[
["Planned CMS","WordPress","Content management for pages and store"],
["Planned shop plugin","WooCommerce","Products, cart, checkout, Cash on Delivery"],
["Theme (planned)","Storefront / Astra","Professional storefront design"],
["Live demo front-end","HTML, CSS, JavaScript","Storefront published for class marking"],
["Hosting (demo)","GitHub Pages","Free public live link, no card required"],
["Version control","GitHub","Source code proof and history"],
["Product data","CSV (WooCommerce format)","One-click import of all 10 products"]])
para("Why WordPress? WordPress with WooCommerce is the most widely used open-source e-commerce combination. It gives product "
"management, categories, coupons, shipping zones and Cash on Delivery without writing a full backend, which suits a semester "
"project timeline. The included setup guide covers hosting, theme, WooCommerce wizard, categories, CSV import, shipping and "
"payment formalities, permalinks for clean product links, SSL and go-live checks.")

h("6. System Design")
para("The store follows a simple three-part design. (1) Presentation: home page sections — header, hero, category cards, product "
"grid, dashboard and footer. (2) Application logic: product catalogue, search/filter/sort, wishlist, cart totals, delivery rule "
"and checkout validation. (3) Data: the 10-product catalogue with SKU, category, rate, old price, rating, reviews and stock; in "
"WordPress this data lives in WooCommerce product records imported from the CSV file.")
para("Customer flow: Login page → Home → Category or Search → Product detail (own link) → Add to Cart → Cart drawer (quantity change) → "
"Checkout form → Order confirmation with order number. Admin flow in WordPress: Dashboard → Products → Import CSV / edit rates "
"and stock → WooCommerce Orders to view Cash on Delivery orders.")
table(["Module","Responsibility"],[
["Catalogue","Stores and displays the 10 products with rates and links"],
["Search & Filter","Keyword search, Beauty/Kitchen filter, price/rating sort"],
["Wishlist","Saves favourite products per visitor"],
["Cart","Quantities, subtotal, delivery charge, grand total"],
["Checkout","Customer details, Cash on Delivery, order confirmation"],
["Dashboard","Product count, total stock, cart value, demo orders"]])

h("7. Product Catalogue — Rates and Links")
para("All rates are in PKR. Each product link is the store address plus its product slug; the same slug becomes the clean "
"WordPress permalink /product/<slug>/ after import.")
rows=[[sku,name,cat,f"PKR {price:,}",f"PKR {old:,}",LIVE+"#product/"+slug] for sku,name,cat,price,old,slug in PRODUCTS]
table(["SKU","Product","Category","Rate","Old Price","Product Link"],rows)

h("8. Features Implemented")
bullets(["Login page opens first with validation, demo customer/admin accounts, registration, show/hide password and logout.",
"COMPLETE ADD TO CART OPERATION: quantity selector on cards and detail page, Buy Now, cart drawer with increase/decrease/direct quantity entry, remove, clear cart, save-for-later and move back to cart, stock-limit validation with toast messages.",
"Coupon engine: NEXORA10, BEAUTY15 and KITCHEN20 with subtotal, discount, delivery (free at PKR 5,000+ after discount, else PKR 250) and grand total shown live.",
"Checkout with full validation and Cash on Delivery, Card, JazzCash and EasyPaisa (simulated) payment fields; stock is reduced when an order is placed.",
"My Orders with tracking steps, cancellation (stock restored) and one-click reorder; profile editing saved for faster checkout.",
"Product reviews submission, related products, recently viewed, price filter and name sorting.",
"Admin panel (admin login): dashboard statistics, revenue, add/edit/delete products, inventory table, order status management and catalogue reset.",
"Attractive hero section with store highlights and category cards in beauty (pink) and kitchen (orange) themes.",
"Product cards with discount badge, rating, reviews, stock, SKU, rate and shareable link.",
"Search, category chips and sorting working together on the catalogue.",
"Product detail view with copy-link button for sharing a single product.",
"Wishlist with counter in the header; cart drawer with quantity +/-, remove, delivery and total.",
"Cash on Delivery checkout with required-field validation and order confirmation number.",
"Store dashboard summary, contact footer and newsletter subscription form.",
"WooCommerce CSV import file containing all 10 products with prices, stock and categories."])

h("9. Testing")
table(["Test","Input / Action","Expected Result","Result"],[
["T-1","Open live store link","Home page loads with 10 products","Pass"],
["T-2","Click Beauty category","Only 5 beauty products show","Pass"],
["T-3","Search 'kettle'","Electric Kettle product shows","Pass"],
["T-4","Sort price low to high","Charcoal Face Mask (PKR 999) first","Pass"],
["T-5","Open a product link directly","That product detail opens","Pass"],
["T-6","Add 2 items to cart, change quantity","Totals update correctly","Pass"],
["T-7","Cart below PKR 5,000","Delivery PKR 250 added","Pass"],
["T-8","Cart above PKR 5,000","Delivery becomes FREE","Pass"],
["T-9","Submit checkout with empty fields","Form blocks submission","Pass"],
["T-10","Place Cash on Delivery order","Confirmation with order number","Pass"],
["T-11","Count products in CSV file","10 rows: 5 Beauty + 5 Kitchen","Pass"],
["T-12","Open store link without login","Login page opens first","Pass"],
["T-13","Login hanif@nexora.pk / Hanif@123","Store opens; logout returns to login","Pass"],
["T-14","Login with wrong password","Error message, store does not open","Pass"],
["T-15","Add Serum x2 + Kettle, apply BEAUTY15","Subtotal 8,497, discount 750, FREE delivery, total 7,747","Pass"],
["T-16","Set Air Fryer quantity 999","Capped at stock 18 with warning","Pass"],
["T-17","Checkout with phone '123'","Validation error, order blocked","Pass"],
["T-18","Place JazzCash order","Confirmation, stock reduced, order in My Orders as Placed","Pass"],
["T-19","Cancel placed order","Status Cancelled, stock restored","Pass"],
["T-20","Admin login, open Admin Panel","Inventory, revenue and order status controls visible","Pass"]])

h("10. Screenshots")
para("The following are genuine screenshots captured from the running Nexora store (login first, then shop).")
import os
SHOTS=[("00-login.png","Screenshot 1 — Login page (opens first)"),("01-home-hero.png","Screenshot 2 — Home page after login (hero + categories)"),
("02-products-grid.png","Screenshot 3 — Product grid (10 products with rates)"),("03-product-detail.png","Screenshot 4 — Product detail view"),
("04-cart.png","Screenshot 5 — Cart drawer with totals"),("05-checkout.png","Screenshot 6 — Cash on Delivery checkout"),
("06-dashboard.png","Screenshot 7 — Admin panel (inventory and orders)"),("07-orders-tracking.png","Screenshot 8 — My Orders with tracking")]
for fn,cap in SHOTS:
    p=d.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER
    p.add_run().add_picture(os.path.expanduser("~/workspace/nexora-online-store/screenshots/"+fn),width=Inches(6.2))
    c=d.add_paragraph(); c.alignment=WD_ALIGN_PARAGRAPH.CENTER
    r=c.add_run(cap); r.bold=True; r.font.size=Pt(10); r.font.color.rgb=RGBColor.from_string("AD1457")

h("11. Limitations")
bullets(["Live demo orders are stored in the browser only; they are not sent to a server or courier.",
"No real online payment gateway is connected; Cash on Delivery is the payment method.",
"Product visuals in the demo are styled graphics; real product photographs should be added in WordPress.",
"Demo accounts and browser-registered accounts are stored locally; password recovery and secure authentication come with WordPress/WooCommerce.",
"Card, JazzCash and EasyPaisa are simulated fields only; no real money moves."])

h("12. Future Work")
bullets(["Move the store to paid WordPress hosting with a custom domain and SSL.",
"Add real product photography, customer reviews and ratings submission.",
"Connect real JazzCash / EasyPaisa / card payment gateways and a courier API for live delivery tracking.",
"Add sale campaigns, abandoned-cart emails and analytics.",
"Expand the catalogue beyond 10 products with sub-categories."])

h("13. Conclusion")
para("Nexora Online Store meets its semester objectives: a professional, attractive e-commerce storefront for beauty and kitchen "
"products with exactly 10 listed products, clear PKR rates, individual product links, working search/filter/sort, wishlist, cart "
"complete cart with coupons, multi-payment checkout, order tracking and an admin panel. The WooCommerce import file and setup guide make the move to a full WordPress store straightforward, "
"and the live demo link allows the teacher to verify the store from any device.")

h("References")
bullets(["WordPress.org — WordPress documentation and theme directory.",
"WooCommerce.com — WooCommerce documentation: products, CSV import, shipping zones, Cash on Delivery.",
"GitHub Pages documentation — publishing a static site.",
"Storefront / Astra theme documentation."])

d.save("/home/hatch/workspace/your_files/Nexora-Online-Store-Semester-Project-Report.docx")
print("saved")
