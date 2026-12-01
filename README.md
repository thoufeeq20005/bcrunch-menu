# B-Crunch Fried Chicken: QR menu + online ordering

- `index.html`: the whole menu website (photos built in). Hosted with GitHub Pages.
- `backend/Code.gs`: Google Apps Script that gives order numbers, emails each order and logs it in Google Sheets.

Customers scan the QR, add dishes, enter name + phone, and get an order number. The shop gets an email for every order.
Prices live in two places: the menu inside `index.html` and `MENU` in `backend/Code.gs`. Change both together.
