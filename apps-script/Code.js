/*
 * ==========================================
 * SETTINGS
 * ==========================================
 */

// Set to true when a sale opens. While false, every order is refused,
// including orders sent straight to this script's own web address.
const ORDERS_OPEN = false;

// Public site, used for links in announcement emails.
const SITE_URL = 'https://pack106.ucheelodge.com';

// Sheet tab that holds the "notify me" sign-up list (created automatically).
const NOTIFY_SHEET = 'Notify List';


function doGet(e) {

  // API endpoint used by the Cloudflare frontend.
  if (e && e.parameter && e.parameter.api === 'inventory') {

    return jsonResponse_({
      success: true,
      ...getCustomerInventory()
    });

  }

  if (e && e.parameter && e.parameter.page === 'admin') {

    return HtmlService
      .createTemplateFromFile('Admin')
      .evaluate()
      .setTitle('Pack 106 Fundraiser - Admin');

  }

  return HtmlService
    .createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Pack 106 Boston Butt Fundraiser');

}




/*
 * ==========================================
 * CLOUDFLARE API - CUSTOMER ORDERS
 * ==========================================
 */

function doPost(e) {

  try {

    if (!e || !e.postData || !e.postData.contents) {
      throw new Error('No order data was received.');
    }

    const payload =
      JSON.parse(e.postData.contents);

    if (payload.action === 'signup') {
      return jsonResponse_(addSignup_(payload));
    }

    if (payload.action === 'unsubscribe') {
      return jsonResponse_(unsubscribe_(payload.token));
    }

    const result =
      submitOrder(payload);

    return jsonResponse_({
      success: true,
      ...result
    });

  } catch (error) {

    console.error(
      'API order failed: ' +
      error.message
    );

    return jsonResponse_({
      success: false,
      error: error.message
    });

  }

}


function jsonResponse_(data) {

  return ContentService
    .createTextOutput(
      JSON.stringify(data)
    )
    .setMimeType(
      ContentService.MimeType.JSON
    );

}


/*
 * ==========================================
 * CUSTOMER ORDER
 * ==========================================
 */

function submitOrder(order) {

  if (!ORDERS_OPEN) {
    throw new Error(
      "Orders are not open right now. Sign up at /notify to hear when they open."
    );
  }

  const lock =
    LockService.getScriptLock();

  lock.waitLock(10000);

  try {

    const ss =
      SpreadsheetApp.getActiveSpreadsheet();

    const ordersSheet =
      ss.getSheetByName('Orders');

    const itemsSheet =
      ss.getSheetByName('Order Items');

    const productsSheet =
      ss.getSheetByName('Products');


    if (!ordersSheet) {
      throw new Error(
        'Orders sheet was not found.'
      );
    }

    if (!itemsSheet) {
      throw new Error(
        'Order Items sheet was not found.'
      );
    }

    if (!productsSheet) {
      throw new Error(
        'Products sheet was not found.'
      );
    }


    /*
     * --------------------------------------
     * VALIDATE QUANTITY
     * --------------------------------------
     */

    const quantity =
      Number(order.quantity);


    if (
      !Number.isInteger(quantity) ||
      quantity < 1
    ) {

      throw new Error(
        'Please select at least one Boston Butt.'
      );

    }


    /*
     * --------------------------------------
     * GET PRODUCT INFORMATION
     * --------------------------------------
     */

    const products =
      productsSheet
        .getDataRange()
        .getValues();


    let startingInventory = 0;

    let unitPrice = 50;


    for (
      let i = 1;
      i < products.length;
      i++
    ) {

      if (
        String(products[i][0])
          .toUpperCase() === 'BUTT'
      ) {

        startingInventory =
          Number(products[i][3]) || 0;

        unitPrice =
          Number(products[i][2]) || 50;

        break;

      }

    }


    /*
     * --------------------------------------
     * CALCULATE TOTAL SOLD
     * --------------------------------------
     */

    const items =
      itemsSheet
        .getDataRange()
        .getValues();


    let totalSold = 0;


    for (
      let i = 1;
      i < items.length;
      i++
    ) {

      totalSold +=
        Number(items[i][2]) || 0;

    }


    /*
     * --------------------------------------
     * CALCULATE REMAINING INVENTORY
     * --------------------------------------
     */

    const remainingInventory =
      startingInventory - totalSold;


    /*
     * --------------------------------------
     * PREVENT OVERSELLING
     * --------------------------------------
     */

    if (
      quantity > remainingInventory
    ) {

      throw new Error(
        'Sorry, only ' +
        remainingInventory +
        ' Boston Butt' +
        (
          remainingInventory === 1
            ? ''
            : 's'
        ) +
        ' remaining.'
      );

    }


    /*
     * --------------------------------------
     * GENERATE ORDER NUMBER
     * --------------------------------------
     */

    const nextOrderNumber =
      ordersSheet.getLastRow();


    const orderNumber =
      'PK-' +
      Utilities.formatString(
        '%04d',
        nextOrderNumber
      );


    /*
     * --------------------------------------
     * CALCULATE TOTAL
     * --------------------------------------
     */

    const timestamp =
      new Date();


    const total =
      quantity * unitPrice;


    /*
     * --------------------------------------
     * SAVE ORDER
     * --------------------------------------
     */

    ordersSheet.appendRow([

      orderNumber,

      timestamp,

      order.name,

      order.phone,

      order.email,

      total,

      order.paymentMethod,

      'NO',

      'NO',

      ''

    ]);


    /*
     * --------------------------------------
     * SAVE ORDER ITEM
     * --------------------------------------
     */

    itemsSheet.appendRow([

      orderNumber,

      'Boston Butt',

      quantity,

      unitPrice,

      total

    ]);


    /*
     * --------------------------------------
     * SEND CUSTOMER CONFIRMATION EMAIL
     * --------------------------------------
     *
     * Email failure will NOT cancel the order.
     */

    sendConfirmationEmail(
      orderNumber,
      order,
      quantity,
      unitPrice,
      total
    );


    /*
     * --------------------------------------
     * RETURN RESULT
     * --------------------------------------
     */

    return {

      orderNumber:
        orderNumber,

      total:
        total,

      paymentMethod:
        order.paymentMethod,

      remainingInventory:
        remainingInventory - quantity

    };


  } finally {

    lock.releaseLock();

  }

}



/*
 * ==========================================
 * CUSTOMER INVENTORY
 * ==========================================
 */

function getCustomerInventory() {

  const ss =
    SpreadsheetApp.getActiveSpreadsheet();

  const productsSheet =
    ss.getSheetByName('Products');

  const itemsSheet =
    ss.getSheetByName('Order Items');


  if (!productsSheet) {
    throw new Error(
      'Products sheet was not found.'
    );
  }


  if (!itemsSheet) {
    throw new Error(
      'Order Items sheet was not found.'
    );
  }


  const products =
    productsSheet
      .getDataRange()
      .getValues();


  let startingInventory = 0;


  for (
    let i = 1;
    i < products.length;
    i++
  ) {

    if (
      String(products[i][0])
        .toUpperCase() ===
      'BUTT'
    ) {

      startingInventory =
        Number(products[i][3]) || 0;

      break;

    }

  }


  const items =
    itemsSheet
      .getDataRange()
      .getValues();


  let totalSold = 0;


  for (
    let i = 1;
    i < items.length;
    i++
  ) {

    totalSold +=
      Number(items[i][2]) || 0;

  }


  const remainingInventory =
    Math.max(
      0,
      startingInventory - totalSold
    );


  return {

    startingInventory:
      startingInventory,

    totalSold:
      totalSold,

    remainingInventory:
      remainingInventory

  };

}


/*
 * ==========================================
 * CUSTOMER CONFIRMATION EMAIL
 * ==========================================
 */

function sendConfirmationEmail(
  orderNumber,
  order,
  quantity,
  unitPrice,
  total
) {

  const email =
    String(order.email || '').trim();


  /*
   * No email address?
   * The order is still valid.
   */

  if (!email) {
    return false;
  }


  /*
   * Google Calendar event.
   *
   * Pickup:
   * April 17, 2027
   * 3:00 PM - 4:00 PM
   *
   * Note:
   * Google Calendar's template URL does not reliably
   * control the customer's reminder settings. The
   * email therefore also clearly states the desired
   * 24-hour reminder.
   */

  const calendarTitle =
    'Pack 106 Boston Butt Pickup';


  const calendarDates =
    '20270417T150000/20270417T160000';


  const calendarDetails =
    'Pack 106 Boston Butt Fundraiser\\n' +
    'Order: ' + orderNumber + '\\n' +
    'Quantity: ' + quantity + '\\n' +
    'Please remember to bring your order number.\\n' +
    'Recommended reminder: 24 hours before pickup.';


  const calendarLocation =
    'Uchee Lodge, 34.32064381987675, -83.479983545341';


  const calendarUrl =
    'https://calendar.google.com/calendar/render' +
    '?action=TEMPLATE' +
    '&text=' +
    encodeURIComponent(calendarTitle) +
    '&dates=' +
    calendarDates +
    '&details=' +
    encodeURIComponent(calendarDetails) +
    '&location=' +
    encodeURIComponent(calendarLocation);


  const subject =
    'Pack 106 Boston Butt Fundraiser - Order ' +
    orderNumber;


  const plainText =
`Thank you for supporting Pack 106!

Your Boston Butt order has been received.

ORDER INFORMATION
------------------------------
Order Number: ${orderNumber}
Boston Butts: ${quantity}
Price: $${unitPrice.toFixed(2)} each
Total: $${total.toFixed(2)}
Payment Method: ${order.paymentMethod || 'Not selected'}

PICKUP INFORMATION
------------------------------
Date: Saturday, April 17, 2027
Time: 3:00 - 4:00 PM
Location: Uchee Lodge

Add pickup to Google Calendar:
${calendarUrl}

Please set a reminder for 24 hours before pickup.

Google Maps:
https://www.google.com/maps/search/?api=1&query=34.32064381987675,-83.479983545341

Please keep this email for your records and bring your order number when you pick up your order.

Thank you for supporting Pack 106!
`;


  const htmlBody =
    '<div style="font-family:Arial,Helvetica,sans-serif;' +
    'max-width:650px;margin:auto;color:#222;">' +

      '<div style="background:#003f87;color:#fff;' +
      'padding:22px;text-align:center;border-bottom:6px solid #fdc116;">' +

        '<div style="font-size:28px;font-weight:900;">' +
          'Pack 106' +
        '</div>' +

        '<div style="font-size:20px;font-weight:700;">' +
          'Boston Butt Fundraiser' +
        '</div>' +

      '</div>' +


      '<div style="padding:24px;">' +

        '<h2 style="color:#0b4f9c;margin-top:0;">' +
          'Thank You for Supporting Pack 106!' +
        '</h2>' +

        '<p>Your Boston Butt order has been received.</p>' +


        '<div style="background:#f5f7f9;border:1px solid #ddd;' +
        'border-radius:8px;padding:18px;margin:20px 0;">' +

          '<h3 style="color:#003f87;margin-top:0;">' +
            'Order Information' +
          '</h3>' +

          '<p><strong>Order Number:</strong> ' +
            orderNumber +
          '</p>' +

          '<p><strong>Boston Butts:</strong> ' +
            quantity +
          '</p>' +

          '<p><strong>Price:</strong> $' +
            unitPrice.toFixed(2) +
            ' each</p>' +

          '<p><strong>Total:</strong> $' +
            total.toFixed(2) +
          '</p>' +

          '<p><strong>Payment Method:</strong> ' +
            escapeHtml_(order.paymentMethod || 'Not selected') +
          '</p>' +

        '</div>' +


        '<div style="background:#fff7e8;border:2px solid #fdc116;' +
        'border-radius:8px;padding:18px;margin:20px 0;">' +

          '<h3 style="color:#003f87;margin-top:0;">' +
            'Pickup Information' +
          '</h3>' +

          '<p><strong>Saturday, April 17, 2027</strong><br>' +
            '3:00 - 4:00 PM<br>' +
            'Uchee Lodge</p>' +

          '<p>' +
            '<a href="https://www.google.com/maps/search/?api=1&query=' +
            '34.32064381987675,-83.479983545341" ' +
            'style="color:#0b4f9c;font-weight:900;">' +
            'Get Directions' +
            '</a>' +
          '</p>' +

          '<p style="margin-bottom:0;">' +
            '<a href="' +
            calendarUrl +
            '" style="display:inline-block;' +
            'background:#fdc116;color:#002855;' +
            'padding:13px 18px;border-radius:6px;' +
            'text-decoration:none;font-weight:900;">' +
            'ADD PICKUP TO GOOGLE CALENDAR' +
            '</a>' +
          '</p>' +

          '<p style="font-size:13px;margin-bottom:0;">' +
            '<strong>Reminder:</strong> Set your calendar reminder ' +
            'for 24 hours before pickup.' +
          '</p>' +

        '</div>' +


        '<p>' +
          'Please keep this email for your records and bring ' +
          'your order number when you pick up your order.' +
        '</p>' +


        '<p style="color:#003f87;font-size:18px;' +
        'font-weight:900;text-align:center;">' +
          'Thank you for supporting Pack 106!' +
        '</p>' +

      '</div>' +

    '</div>';


  try {

    MailApp.sendEmail({

      to: email,

      subject: subject,

      body: plainText,

      htmlBody: htmlBody

    });


    return true;

  } catch (error) {

    console.error(
      'Confirmation email failed: ' +
      error.message
    );

    return false;

  }

}


/*
 * ==========================================
 * HTML ESCAPE HELPER
 * ==========================================
 */

function escapeHtml_(value) {

  return String(value)

    .replace(/&/g, '&amp;')

    .replace(/</g, '&lt;')

    .replace(/>/g, '&gt;')

    .replace(/"/g, '&quot;')

    .replace(/'/g, '&#039;');

}


/*
 * ==========================================
 * ADMIN LOGIN
 * ==========================================
 */

function adminLogin(password) {

  const storedPassword =
    PropertiesService
      .getScriptProperties()
      .getProperty('ADMIN_PASSWORD');


  if (!storedPassword) {

    throw new Error(
      'ADMIN_PASSWORD has not been configured.'
    );

  }


  if (
    password !== storedPassword
  ) {

    throw new Error(
      'Invalid password.'
    );

  }


  const token =
    Utilities.getUuid();


  CacheService
    .getScriptCache()
    .put(
      'ADMIN_' + token,
      'AUTHORIZED',
      21600
    );


  return token;

}


/*
 * ==========================================
 * VERIFY ADMIN SESSION
 * ==========================================
 */

function verifyAdmin(token) {

  if (!token) {

    throw new Error(
      'You are not logged in.'
    );

  }


  const authorized =
    CacheService
      .getScriptCache()
      .get(
        'ADMIN_' + token
      );


  if (
    authorized !== 'AUTHORIZED'
  ) {

    throw new Error(
      'Your login session has expired.'
    );

  }


  return true;

}


/*
 * ==========================================
 * SEARCH ORDERS
 * ==========================================
 */

function searchOrders(
  searchTerm,
  token
) {

  verifyAdmin(token);


  const ss =
    SpreadsheetApp
      .getActiveSpreadsheet();


  const sheet =
    ss.getSheetByName('Orders');


  if (!sheet) {

    throw new Error(
      'Orders sheet was not found.'
    );

  }


  const data =
    sheet
      .getDataRange()
      .getValues();


  const search =
    String(searchTerm)
      .toLowerCase()
      .trim();


  const results = [];


  for (
    let i = 1;
    i < data.length;
    i++
  ) {

    const row =
      data[i];


    const orderNumber =
      String(row[0]);


    const name =
      String(row[2]);


    const phone =
      String(row[3]);


    const email =
      String(row[4]);


    const matches =

      orderNumber
        .toLowerCase()
        .includes(search)

      ||

      name
        .toLowerCase()
        .includes(search)

      ||

      phone
        .toLowerCase()
        .includes(search)

      ||

      email
        .toLowerCase()
        .includes(search);


    if (matches) {

      const quantity =
        getOrderQuantity(
          orderNumber
        );


      results.push({

        orderNumber:
          orderNumber,

        name:
          name,

        phone:
          phone,

        email:
          email,

        total:
          Number(row[5]),

        paymentMethod:
          String(row[6]),

        paid:
          String(row[7]),

        pickup:
          String(row[8]),

        quantity:
          quantity

      });

    }

  }


  return results;

}


/*
 * ==========================================
 * GET ORDER QUANTITY
 * ==========================================
 */

function getOrderQuantity(
  orderNumber
) {

  const ss =
    SpreadsheetApp
      .getActiveSpreadsheet();


  const sheet =
    ss.getSheetByName(
      'Order Items'
    );


  if (!sheet) {

    return 0;

  }


  const data =
    sheet
      .getDataRange()
      .getValues();


  let quantity = 0;


  for (
    let i = 1;
    i < data.length;
    i++
  ) {

    if (
      String(data[i][0]) ===
      String(orderNumber)
    ) {

      quantity +=
        Number(data[i][2]);

    }

  }


  return quantity;

}


/*
 * ==========================================
 * MARK PAID / UNPAID
 * ==========================================
 */

function togglePaid(
  orderNumber,
  token
) {

  verifyAdmin(token);


  const ss =
    SpreadsheetApp
      .getActiveSpreadsheet();


  const sheet =
    ss.getSheetByName('Orders');


  const data =
    sheet
      .getDataRange()
      .getValues();


  for (
    let i = 1;
    i < data.length;
    i++
  ) {

    if (
      String(data[i][0]) ===
      String(orderNumber)
    ) {

      const current =
        String(data[i][7]);


      const newValue =
        current === 'YES'
          ? 'NO'
          : 'YES';


      sheet
        .getRange(i + 1, 8)
        .setValue(newValue);


      return;

    }

  }


  throw new Error(
    'Order ' +
    orderNumber +
    ' was not found.'
  );

}


/*
 * ==========================================
 * MARK PICKED UP / NOT PICKED UP
 * ==========================================
 */

function togglePickup(
  orderNumber,
  token
) {

  verifyAdmin(token);


  const ss =
    SpreadsheetApp
      .getActiveSpreadsheet();


  const sheet =
    ss.getSheetByName('Orders');


  const data =
    sheet
      .getDataRange()
      .getValues();


  for (
    let i = 1;
    i < data.length;
    i++
  ) {

    if (
      String(data[i][0]) ===
      String(orderNumber)
    ) {

      const current =
        String(data[i][8]);


      const newValue =
        current === 'YES'
          ? 'NO'
          : 'YES';


      sheet
        .getRange(i + 1, 9)
        .setValue(newValue);


      return;

    }

  }


  throw new Error(
    'Order ' +
    orderNumber +
    ' was not found.'
  );

}


/*
 * ==========================================
 * DASHBOARD STATISTICS
 * ==========================================
 */

function getDashboardStats(token) {

  verifyAdmin(token);


  const ss =
    SpreadsheetApp
      .getActiveSpreadsheet();


  const ordersSheet =
    ss.getSheetByName('Orders');


  const itemsSheet =
    ss.getSheetByName('Order Items');


  const productsSheet =
    ss.getSheetByName('Products');


  if (!ordersSheet) {

    throw new Error(
      'Orders sheet was not found.'
    );

  }


  if (!itemsSheet) {

    throw new Error(
      'Order Items sheet was not found.'
    );

  }


  const orders =
    ordersSheet
      .getDataRange()
      .getValues();


  const items =
    itemsSheet
      .getDataRange()
      .getValues();


  let totalOrders = 0;

  let totalButts = 0;

  let totalSales = 0;

  let paidOrders = 0;

  let unpaidOrders = 0;

  let pickedUpOrders = 0;

  let waitingOrders = 0;

  let paidButts = 0;

  let pickedUpButts = 0;


  /*
   * --------------------------------------
   * PROCESS ORDERS
   * --------------------------------------
   */

  for (
    let i = 1;
    i < orders.length;
    i++
  ) {

    const row =
      orders[i];


    const orderNumber =
      String(row[0]);


    const total =
      Number(row[5]) || 0;


    const paid =
      String(row[7])
        .toUpperCase();


    const pickup =
      String(row[8])
        .toUpperCase();


    if (!orderNumber) {

      continue;

    }


    totalOrders++;

    totalSales += total;


    if (paid === 'YES') {

      paidOrders++;

    } else {

      unpaidOrders++;

    }


    if (pickup === 'YES') {

      pickedUpOrders++;

    } else {

      waitingOrders++;

    }


    let quantity = 0;


    for (
      let j = 1;
      j < items.length;
      j++
    ) {

      if (
        String(items[j][0]) ===
        orderNumber
      ) {

        quantity +=
          Number(items[j][2]) || 0;

      }

    }


    totalButts += quantity;


    if (paid === 'YES') {

      paidButts += quantity;

    }


    if (pickup === 'YES') {

      pickedUpButts += quantity;

    }

  }


  /*
   * --------------------------------------
   * INVENTORY
   * --------------------------------------
   */

  let startingInventory = 0;


  if (productsSheet) {

    const products =
      productsSheet
        .getDataRange()
        .getValues();


    for (
      let i = 1;
      i < products.length;
      i++
    ) {

      if (
        String(products[i][0])
          .toUpperCase() ===
        'BUTT'
      ) {

        startingInventory =
          Number(products[i][3]) || 0;

        break;

      }

    }

  }


  const remainingInventory =
    startingInventory -
    totalButts;


  /*
   * --------------------------------------
   * RETURN DASHBOARD DATA
   * --------------------------------------
   */

  return {

    totalOrders:
      totalOrders,

    totalButts:
      totalButts,

    totalSales:
      totalSales,

    paidOrders:
      paidOrders,

    unpaidOrders:
      unpaidOrders,

    pickedUpOrders:
      pickedUpOrders,

    waitingOrders:
      waitingOrders,

    paidButts:
      paidButts,

    pickedUpButts:
      pickedUpButts,

    startingInventory:
      startingInventory,

    remainingInventory:
      remainingInventory

  };

}