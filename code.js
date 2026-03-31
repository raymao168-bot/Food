/**
 * Restaurant Food Delivery & Management System
 * Backend script for Google Apps Script
 * This script handles all server-side functions for the application
 */

// Configuration
const CONFIG = {
  SPREADSHEET_ID: SpreadsheetApp.getActiveSpreadsheet(), // Will be set on document open
  SHEETS: {
    USERS: "Users",
    ITEMS: "Items",
    CATEGORIES: "Categories",
    EMPLOYEES: "Employees",
    DEPARTMENTS: "Departments",
    VEHICLES: "Vehicles",
    EXPENSES: "Expenses",
    ORDERS: "Orders",
    ORDER_ITEMS: "OrderItems",
    INVOICES: "Invoices",
    INVOICE_ITEMS: "InvoiceItems",
    PIN_CODES: "PinCodes",
    SETTINGS: "Settings"
  }
};

// Global variables
let userSession = null;
let spreadsheet =SpreadsheetApp.getActiveSpreadsheet();

/**
 * Executed when the document is opened
 */
function onOpen() {
  spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  CONFIG.SPREADSHEET_ID = spreadsheet.getId();
  
  // Create custom menu
  spreadsheet.addMenu("Restaurant Management", [
    {name: "Launch App", functionName: "launchApp"},
    {name: "Initialize System", functionName: "initializeSystem"},
    {name: "Reset All Data", functionName: "confirmResetData"}
  ]);
}

/**
 * Launch the web app
 */
function launchApp() {
  const url = ScriptApp.getService().getUrl();
  const html = HtmlService.createHtmlOutput(
    `<p>Opening the Restaurant Management System...</p>
     <script>window.open("${url}", "_blank");</script>`
  )
  .setWidth(300)
  .setHeight(100);
  
  SpreadsheetApp.getUi().showModalDialog(html, 'Launching App');
}

/**
 * Includes HTML files like partials or templates
 * @param {string} filename - The name of the HTML file to include
 * @returns {string} The content of the HTML file
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}


/**
 * Initialize the system by creating required sheets and sample data
 */
function initializeSystem() {
  try {
    // Get all sheet names
    const sheets = spreadsheet.getSheets();
    const sheetNames = sheets.map(sheet => sheet.getName());
    
    // Create missing sheets
    Object.values(CONFIG.SHEETS).forEach(sheetName => {
      if (!sheetNames.includes(sheetName)) {
        spreadsheet.insertSheet(sheetName);
      }
    });
    
    // Initialize sheets with headers
    initializeUsersSheet();
    initializeItemsSheet();
    initializeCategoriesSheet();
    initializeEmployeesSheet();
    initializeDepartmentsSheet();
    initializeVehiclesSheet();
    initializeExpensesSheet();
    initializeOrdersSheet();
    initializeOrderItemsSheet();
    initializeInvoicesSheet();
    initializeInvoiceItemsSheet();
    initializePinCodesSheet();
    initializeSettingsSheet();
    
    // Add sample data
    createSampleData();
    
    // Show success message
    const ui = SpreadsheetApp.getUi();
    ui.alert('System Initialized', 'The restaurant management system has been initialized successfully.', ui.ButtonSet.OK);
  } catch (error) {
    Logger.log('Error initializing system: ' + error.message);
    const ui = SpreadsheetApp.getUi();
    ui.alert('Error', 'Failed to initialize system: ' + error.message, ui.ButtonSet.OK);
  }
}

/**
 * Confirm data reset
 */
function confirmResetData() {
  const ui = SpreadsheetApp.getUi();
  const response = ui.alert(
    'Confirm Reset',
    'WARNING: This will delete ALL data in the system. Are you sure you want to continue?',
    ui.ButtonSet.YES_NO
  );
  
  if (response === ui.Button.YES) {
    resetAllData();
  }
}

/**
 * Reset all data in the system
 */
function resetAllData() {
  try {
    // Clear all sheets except settings
    Object.values(CONFIG.SHEETS).forEach(sheetName => {
      if (sheetName !== CONFIG.SHEETS.SETTINGS) {
        const sheet = spreadsheet.getSheetByName(sheetName);
        if (sheet) {
          // Get the number of rows to clear
          const lastRow = Math.max(sheet.getLastRow(), 1);
          
          if (lastRow > 1) {
            // Clear data but leave headers
            sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).clearContent();
          }
        }
      }
    });
    
    // Reinitialize with sample data
    createSampleData();
    
    // Show success message
    const ui = SpreadsheetApp.getUi();
    ui.alert('Reset Complete', 'All data has been reset successfully.', ui.ButtonSet.OK);
  } catch (error) {
    Logger.log('Error resetting data: ' + error.message);
    const ui = SpreadsheetApp.getUi();
    ui.alert('Error', 'Failed to reset data: ' + error.message, ui.ButtonSet.OK);
  }
}

/**
 * Initialize Users sheet with headers
 */
function initializeUsersSheet() {
  const sheet = spreadsheet.getSheetByName(CONFIG.SHEETS.USERS);
  
  // Check if the sheet already has data
  if (sheet.getLastRow() === 0) {
    sheet.appendRow([
      'ID', 'Username', 'Password', 'Name', 'Role', 'Email', 'Created'
    ]);
    
    // Format header row
    sheet.getRange(1, 1, 1, 7).setBackground('#4285F4').setFontColor('#FFFFFF').setFontWeight('bold');
  }
}

/**
 * Initialize Items sheet with headers
 */
function initializeItemsSheet() {
  const sheet = spreadsheet.getSheetByName(CONFIG.SHEETS.ITEMS);
  
  // Check if the sheet already has data
  if (sheet.getLastRow() === 0) {
    sheet.appendRow([
      'ID', 'Name', 'Category', 'Price', 'Discount', 'MinOrder', 'DeliveryCharge', 
      'Tax1', 'Tax2', 'Description', 'ImageUrl', 'Status', 'Created', 'Modified'
    ]);
    
    // Format header row
    sheet.getRange(1, 1, 1, 14).setBackground('#4285F4').setFontColor('#FFFFFF').setFontWeight('bold');
  }
}

/**
 * Initialize Categories sheet with headers
 */
function initializeCategoriesSheet() {
  const sheet = spreadsheet.getSheetByName(CONFIG.SHEETS.CATEGORIES);
  
  // Check if the sheet already has data
  if (sheet.getLastRow() === 0) {
    sheet.appendRow([
      'ID', 'Name', 'Description', 'Status'
    ]);
    
    // Format header row
    sheet.getRange(1, 1, 1, 4).setBackground('#4285F4').setFontColor('#FFFFFF').setFontWeight('bold');
  }
}

/**
 * Initialize Employees sheet with headers
 */
function initializeEmployeesSheet() {
  const sheet = spreadsheet.getSheetByName(CONFIG.SHEETS.EMPLOYEES);
  
  // Check if the sheet already has data
  if (sheet.getLastRow() === 0) {
    sheet.appendRow([
      'ID', 'Name', 'Department', 'Salary', 'Mobile', 'IdDetails', 'ProfilePic', 'Status', 'Created', 'Modified'
    ]);
    
    // Format header row
    sheet.getRange(1, 1, 1, 10).setBackground('#4285F4').setFontColor('#FFFFFF').setFontWeight('bold');
  }
}

/**
 * Initialize Departments sheet with headers
 */
function initializeDepartmentsSheet() {
  const sheet = spreadsheet.getSheetByName(CONFIG.SHEETS.DEPARTMENTS);
  
  // Check if the sheet already has data
  if (sheet.getLastRow() === 0) {
    sheet.appendRow([
      'ID', 'Name', 'Description', 'Status'
    ]);
    
    // Format header row
    sheet.getRange(1, 1, 1, 4).setBackground('#4285F4').setFontColor('#FFFFFF').setFontWeight('bold');
  }
}

/**
 * Initialize Vehicles sheet with headers
 */
function initializeVehiclesSheet() {
  const sheet = spreadsheet.getSheetByName(CONFIG.SHEETS.VEHICLES);
  
  // Check if the sheet already has data
  if (sheet.getLastRow() === 0) {
    sheet.appendRow([
      'ID', 'Name', 'Number', 'KM', 'Details', 'Status', 'Created', 'Modified'
    ]);
    
    // Format header row
    sheet.getRange(1, 1, 1, 8).setBackground('#4285F4').setFontColor('#FFFFFF').setFontWeight('bold');
  }
}

/**
 * Initialize Expenses sheet with headers
 */
function initializeExpensesSheet() {
  const sheet = spreadsheet.getSheetByName(CONFIG.SHEETS.EXPENSES);
  
  // Check if the sheet already has data
  if (sheet.getLastRow() === 0) {
    sheet.appendRow([
      'ID', 'Date', 'Category', 'Description', 'Amount', 'Created', 'Modified'
    ]);
    
    // Format header row
    sheet.getRange(1, 1, 1, 7).setBackground('#4285F4').setFontColor('#FFFFFF').setFontWeight('bold');
  }
}

/**
 * Initialize Orders sheet with headers
 */
function initializeOrdersSheet() {
  const sheet = spreadsheet.getSheetByName(CONFIG.SHEETS.ORDERS);
  
  // Check if the sheet already has data
  if (sheet.getLastRow() === 0) {
    sheet.appendRow([
      'ID', 'OrderID', 'OrderDate', 'CustomerName', 'CustomerMobile', 'CustomerEmail', 
      'DeliveryAddress', 'PIN', 'City', 'OrderType', 'PaymentMethod', 'TransactionID',
      'Subtotal', 'Discount', 'Tax', 'DeliveryCharge', 'TotalAmount', 'Driver', 'Vehicle',
      'KMRun', 'Status', 'Created', 'Modified'
    ]);
    
    // Format header row
    sheet.getRange(1, 1, 1, 23).setBackground('#4285F4').setFontColor('#FFFFFF').setFontWeight('bold');
  }
}

/**
 * Initialize OrderItems sheet with headers
 */
function initializeOrderItemsSheet() {
  const sheet = spreadsheet.getSheetByName(CONFIG.SHEETS.ORDER_ITEMS);
  
  // Check if the sheet already has data
  if (sheet.getLastRow() === 0) {
    sheet.appendRow([
      'ID', 'OrderID', 'ItemID', 'ItemName', 'Price', 'Quantity', 'Discount', 'Total'
    ]);
    
    // Format header row
    sheet.getRange(1, 1, 1, 8).setBackground('#4285F4').setFontColor('#FFFFFF').setFontWeight('bold');
  }
}

/**
 * Initialize Invoices sheet with headers
 */
function initializeInvoicesSheet() {
  const sheet = spreadsheet.getSheetByName(CONFIG.SHEETS.INVOICES);
  
  // Check if the sheet already has data
  if (sheet.getLastRow() === 0) {
    sheet.appendRow([
      'ID', 'InvoiceNumber', 'Date', 'OrderID', 'CustomerName', 'CustomerMobile', 'CustomerEmail', 
      'CustomerAddress', 'CustomerPIN', 'Subtotal', 'Discount', 'Tax', 'DeliveryCharge', 'Total', 
      'PaymentMethod', 'TransactionID', 'Status', 'Driver', 'Vehicle', 'KMRun', 'Created', 'Modified'
    ]);
    
    // Format header row
    sheet.getRange(1, 1, 1, 22).setBackground('#4285F4').setFontColor('#FFFFFF').setFontWeight('bold');
  }
}

/**
 * Initialize InvoiceItems sheet with headers
 */
function initializeInvoiceItemsSheet() {
  const sheet = spreadsheet.getSheetByName(CONFIG.SHEETS.INVOICE_ITEMS);
  
  // Check if the sheet already has data
  if (sheet.getLastRow() === 0) {
    sheet.appendRow([
      'ID', 'InvoiceID', 'ItemID', 'ItemName', 'Price', 'Quantity', 'Discount', 'Total'
    ]);
    
    // Format header row
    sheet.getRange(1, 1, 1, 8).setBackground('#4285F4').setFontColor('#FFFFFF').setFontWeight('bold');
  }
}

/**
 * Initialize PinCodes sheet with headers
 */
function initializePinCodesSheet() {
  const sheet = spreadsheet.getSheetByName(CONFIG.SHEETS.PIN_CODES);
  
  // Check if the sheet already has data
  if (sheet.getLastRow() === 0) {
    sheet.appendRow([
      'ID', 'PinCode', 'Area', 'City', 'Status'
    ]);
    
    // Format header row
    sheet.getRange(1, 1, 1, 5).setBackground('#4285F4').setFontColor('#FFFFFF').setFontWeight('bold');
  }
}

/**
 * Initialize Settings sheet with headers
 */
function initializeSettingsSheet() {
  const sheet = spreadsheet.getSheetByName(CONFIG.SHEETS.SETTINGS);
  
  // Check if the sheet already has data
  if (sheet.getLastRow() === 0) {
    sheet.appendRow([
      'Setting', 'Value', 'Description'
    ]);
    
    // Format header row
    sheet.getRange(1, 1, 1, 3).setBackground('#4285F4').setFontColor('#FFFFFF').setFontWeight('bold');
    
    // Add default settings
    sheet.appendRow(['RestaurantName', 'FoodExpress', 'Name of the restaurant']);
    sheet.appendRow(['RestaurantAddress', '123 Restaurant Street, Foodville', 'Address of the restaurant']);
    sheet.appendRow(['RestaurantPhone', '(123) 456-7890', 'Contact phone number']);
    sheet.appendRow(['RestaurantEmail', 'info@foodexpress.com', 'Contact email address']);
    sheet.appendRow(['TaxName1', 'CGST', 'Name of the first tax']);
    sheet.appendRow(['TaxName2', 'SGST', 'Name of the second tax']);
    sheet.appendRow(['MinimumOrderValue', '100', 'Minimum order value for online orders']);
    sheet.appendRow(['LastOrderNumber', '1000', 'Last used order number']);
    sheet.appendRow(['LastInvoiceNumber', '1000', 'Last used invoice number']);
  }
}

/**
 * Create sample data in all sheets
 */
function createSampleData() {
  // Add sample users if none exist
  createSampleUsers();
  
  // Add sample categories if none exist
  createSampleCategories();
  
  // Add sample departments if none exist
  createSampleDepartments();
  
  // Add sample items if none exist
  createSampleItems();
  
  // Add sample employees if none exist
  createSampleEmployees();
  
  // Add sample vehicles if none exist
  createSampleVehicles();
  
  // Add sample PIN codes if none exist
  createSamplePinCodes();
  
  // Add sample expenses if none exist
  createSampleExpenses();
  
  // Add sample orders and order items if none exist
  createSampleOrders();
  
  // Add sample invoices and invoice items if none exist
  createSampleInvoices();
}

/**
 * Create sample users
 */
function createSampleUsers() {
  const sheet = spreadsheet.getSheetByName(CONFIG.SHEETS.USERS);
  
  // Check if users already exist
  if (sheet.getLastRow() <= 1) {
    // Admin user
    sheet.appendRow([
      generateUniqueId(), 'admin', 'admin123', 'Admin User', 'admin', 'admin@foodexpress.com', new Date()
    ]);
    
    // Cashier user
    sheet.appendRow([
      generateUniqueId(), 'cashier', 'cashier123', 'Cashier User', 'cashier', 'cashier@foodexpress.com', new Date()
    ]);
  }
}

/**
 * Create sample categories
 */
function createSampleCategories() {
  const sheet = spreadsheet.getSheetByName(CONFIG.SHEETS.CATEGORIES);
  
  // Check if categories already exist
  if (sheet.getLastRow() <= 1) {
    const categories = [
      ['Appetizers', 'Starters and small bites'],
      ['Main Course', 'Main dishes'],
      ['Desserts', 'Sweet treats'],
      ['Beverages', 'Drinks and refreshments'],
      ['Combos', 'Meal combinations'],
      ['Specials', 'Chef special items']
    ];
    
    categories.forEach(category => {
      sheet.appendRow([
        generateUniqueId(), category[0], category[1], 'Active'
      ]);
    });
  }
}

/**
 * Create sample departments
 */
function createSampleDepartments() {
  const sheet = spreadsheet.getSheetByName(CONFIG.SHEETS.DEPARTMENTS);
  
  // Check if departments already exist
  if (sheet.getLastRow() <= 1) {
    const departments = [
      ['Kitchen', 'Food preparation staff'],
      ['Service', 'Waiters and servers'],
      ['Delivery', 'Delivery personnel'],
      ['Management', 'Managers and admins'],
      ['Cashier', 'Handles billing and payments']
    ];
    
    departments.forEach(dept => {
      sheet.appendRow([
        generateUniqueId(), dept[0], dept[1], 'Active'
      ]);
    });
  }
}

/**
 * Create sample items
 */
function createSampleItems() {
  const sheet =  spreadsheet.getSheetByName(CONFIG.SHEETS.ITEMS);
  //  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Employees');
  // Check if items already exist
  if (sheet.getLastRow() <= 1) {
    const items = [
      // Format: Name, Category, Price, Discount, MinOrder, DeliveryCharge, Tax1, Tax2, Description, ImageUrl
      ['Chicken Tikka', 'Appetizers', 250, 0, 100, 30, 5, 5, 'Spicy grilled chicken pieces marinated in yogurt and spices', 'https://pixabay.com/get/g520d9a208b8e261c8611e36e4bfb675e59317d8cc846128d9ae82369a8623a75e37489958ed45efde5576036c8dfbdaea50aadb53db7c60039695d6a3520b9d1_1280.jpg'],
      ['Paneer Butter Masala', 'Main Course', 350, 5, 100, 30, 5, 5, 'Cottage cheese cubes in a rich tomato and butter sauce', 'https://pixabay.com/get/gfb19974a9a44eb62c60db4156b024994757485e3b3855ee71325c11da72022148068e558923231aca50aff708ec984418bc79142dc4520d7a967d7529973d13b_1280.jpg'],
      ['Chocolate Brownie', 'Desserts', 150, 0, 100, 30, 5, 5, 'Warm chocolate brownie served with vanilla ice cream', 'https://pixabay.com/get/g6ef05b262cbb91e2e9bbc9f737edd536e3e84b7b8700ecb5570390285cc69beeddbac7dfd8df2dd793dbef5d6e4a786bb98505cd27e72aab6efd17485dc048e3_1280.jpg'],
      ['Mango Lassi', 'Beverages', 120, 0, 100, 30, 5, 5, 'Sweet yogurt drink flavored with mango pulp', 'https://pixabay.com/get/g5f7bd729586d5fed8f19b2d95a5c527113ef04b803a6763708345acecd9ac8f282c1c110bcbbad2e2f71a8d1c2e59295473d5a595127a44fa3f0dd889e740d4d_1280.jpg'],
      ['Family Feast', 'Combos', 1200, 10, 100, 0, 5, 5, 'Complete meal for 4 people with 2 appetizers, 3 main courses, 2 desserts', 'https://pixabay.com/get/gf167d8a7f4cf63f2d3d01b514204af5fc3c23ce52ebc324d0585e0bbe1c30ee360fe91ea9f224aa59d1e2dc190c6321fc742b7fbd4c898e0aceed34e50be6d10_1280.jpg'],
      ['Chef Special Biryani', 'Specials', 450, 5, 100, 30, 5, 5, 'Fragrant basmati rice cooked with choice of meat and aromatic spices', 'https://pixabay.com/get/gc6de4a1635fa0e3de1187ac38aafd9d7a0d5f6b564f60c0da5cce3a4cea0962295558f3add48faa098ca0ad699704a096482dbf45c9cee4256ea9f70865d800d_1280.jpg']
    ];
    
    const now = new Date();
    
    items.forEach(item => {
      sheet.appendRow([
        generateUniqueId(),  // ID
        item[0],            // Name
        item[1],            // Category
        item[2],            // Price
        item[3],            // Discount
        item[4],            // MinOrder
        item[5],            // DeliveryCharge
        item[6],            // Tax1
        item[7],            // Tax2
        item[8],            // Description
        item[9],            // ImageUrl
        'Active',           // Status
        now,                // Created
        now                 // Modified
      ]);
    });
  }
}

/**
 * Create sample employees
 */
function createSampleEmployees() {
 // const sheet = spreadsheet.getSheetByName(CONFIG.SHEETS.EMPLOYEES);
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Employees');
  // Check if employees already exist
  if (sheet.getLastRow() <= 1) {
    const employees = [
      // Format: Name, Department, Salary, Mobile, IdDetails, ProfilePic
      ['John Doe', 'Kitchen', 35000, '+91 9876543210', 'ID: EMP123', 'https://pixabay.com/get/g4c80a47177158586c3049fc85c8677de5aad5e1faa5b55d9e3bd3c7a7fa6addf8c0d60a284a0fd28cfb4491f6be5083ebaccf99ed515908789c92e95b649ac2d_1280.jpg'],
      ['Mary Smith', 'Service', 25000, '+91 9876543211', 'ID: EMP124', 'https://pixabay.com/get/g3d6a6fa5b97acfecc496d44de83f7c7421a6283c76306e5a9f6a308c844201a4c483cca95122e13cf365dc0dc0dea7f46d068c3e9b5deb5018d5dedebdbc7fde_1280.jpg'],
      ['Raj Kumar', 'Delivery', 20000, '+91 9876543212', 'ID: EMP125', 'https://pixabay.com/get/gc405e2bd121e529da39f91d6268afdb2d848099c48e4cc2d7a30d164c0d33777f821483dff64694d04091bc3a1a2209834975a1b02aa5dfc4b783cc8825301be_1280.jpg'],
      ['Sara Khan', 'Management', 45000, '+91 9876543213', 'ID: EMP126', 'https://pixabay.com/get/g3d6a6fa5b97acfecc496d44de83f7c7421a6283c76306e5a9f6a308c844201a4c483cca95122e13cf365dc0dc0dea7f46d068c3e9b5deb5018d5dedebdbc7fde_1280.jpg'],
      ['David Wilson', 'Cashier', 28000, '+91 9876543214', 'ID: EMP127', 'https://pixabay.com/get/gc405e2bd121e529da39f91d6268afdb2d848099c48e4cc2d7a30d164c0d33777f821483dff64694d04091bc3a1a2209834975a1b02aa5dfc4b783cc8825301be_1280.jpg']
    ];
    
    const now = new Date();
    
    employees.forEach(emp => {
      sheet.appendRow([
        generateUniqueId(),  // ID
        emp[0],             // Name
        emp[1],             // Department
        emp[2],             // Salary
        emp[3],             // Mobile
        emp[4],             // IdDetails
        emp[5],             // ProfilePic
        'Active',           // Status
        now,                // Created
        now                 // Modified
      ]);
    });
  }
}

/**
 * Create sample vehicles
 */
function createSampleVehicles() {
  const sheet = spreadsheet.getSheetByName(CONFIG.SHEETS.VEHICLES);
  
  // Check if vehicles already exist
  if (sheet.getLastRow() <= 1) {
    const vehicles = [
      // Format: Name, Number, KM, Details
      ['Honda Activa', 'MH-01-AB-1234', 5000, 'Scooter for short distance deliveries'],
      ['Hero Splendor', 'MH-01-CD-5678', 7500, 'Motorcycle for medium distance deliveries'],
      ['Tata Ace', 'MH-01-EF-9012', 12000, 'Mini truck for bulk orders and long distance deliveries'],
      ['Mahindra Bolero', 'MH-01-GH-3456', 8500, 'Pickup for catering orders']
    ];
    
    const now = new Date();
    
    vehicles.forEach(vehicle => {
      sheet.appendRow([
        generateUniqueId(),   // ID
        vehicle[0],          // Name
        vehicle[1],          // Number
        vehicle[2],          // KM
        vehicle[3],          // Details
        'Active',            // Status
        now,                 // Created
        now                  // Modified
      ]);
    });
  }
}

/**
 * Create sample PIN codes
 */
function createSamplePinCodes() {
  const sheet = spreadsheet.getSheetByName(CONFIG.SHEETS.PIN_CODES);
  
  // Check if PIN codes already exist
  if (sheet.getLastRow() <= 1) {
    const pinCodes = [
      // Format: PinCode, Area, City
      ['400001', 'Fort', 'Mumbai'],
      ['400002', 'Colaba', 'Mumbai'],
      ['400003', 'Churchgate', 'Mumbai'],
      ['400004', 'Marine Lines', 'Mumbai'],
      ['400005', 'Mahalaxmi', 'Mumbai'],
      ['400006', 'Worli', 'Mumbai']
    ];
    
    pinCodes.forEach(pin => {
      sheet.appendRow([
        generateUniqueId(),  // ID
        pin[0],             // PinCode
        pin[1],             // Area
        pin[2],             // City
        'Active'            // Status
      ]);
    });
  }
}

/**
 * Create sample expenses
 */
function createSampleExpenses() {
  const sheet = spreadsheet.getSheetByName(CONFIG.SHEETS.EXPENSES);
  
  // Check if expenses already exist
  if (sheet.getLastRow() <= 1) {
    const now = new Date();
    const lastMonth = new Date(now.getFullYear(), now.getMonth() - 1, 15);
    const yesterday = new Date(now.getFullYear(), now.getMonth(), now.getDate() - 1);
    
    const expenses = [
      // Format: Date, Category, Description, Amount
      [lastMonth, 'Material Cost', 'Grocery supplies for the month', 25000],
      [lastMonth, 'Room Rent', 'Restaurant space rent for the month', 45000],
      [lastMonth, 'Electricity Bill', 'Electricity charges for the month', 12000],
      [yesterday, 'Salary', 'Staff salary payments', 150000],
      [now, 'Maintenance', 'Kitchen equipment repairs', 5000]
    ];
    
    expenses.forEach(expense => {
      sheet.appendRow([
        generateUniqueId(),   // ID
        expense[0],          // Date
        expense[1],          // Category
        expense[2],          // Description
        expense[3],          // Amount
        now,                 // Created
        now                  // Modified
      ]);
    });
  }
}

/**
 * Create sample orders and order items
 */
function createSampleOrders() {
  const ordersSheet = spreadsheet.getSheetByName(CONFIG.SHEETS.ORDERS);
  const orderItemsSheet = spreadsheet.getSheetByName(CONFIG.SHEETS.ORDER_ITEMS);
  
  // Check if orders already exist
  if (ordersSheet.getLastRow() <= 1) {
    // Get items data
    const items = getItems();
    if (!items || items.length === 0) return;
    
    // Get settings data
    const settingsSheet = spreadsheet.getSheetByName(CONFIG.SHEETS.SETTINGS);
    const settingsData = settingsSheet.getDataRange().getValues();
    let lastOrderNumber = 1000;
    
    // Find lastOrderNumber setting
    for (let i = 1; i < settingsData.length; i++) {
      if (settingsData[i][0] === 'LastOrderNumber') {
        lastOrderNumber = parseInt(settingsData[i][1]);
        break;
      }
    }
    
    const now = new Date();
    const yesterday = new Date(now.getFullYear(), now.getMonth(), now.getDate() - 1);
    
    const orders = [
      // Format: OrderDate, CustomerName, CustomerMobile, CustomerEmail, DeliveryAddress, PIN, City, OrderType, PaymentMethod, TransactionID, Status
      [now, 'Amit Sharma', '+91 9876543220', 'amit@example.com', '123 Main St, Andheri', '400001', 'Mumbai', 'Online', 'Cash on Delivery', '', 'Pending'],
      [yesterday, 'Priya Patel', '+91 9876543221', 'priya@example.com', '456 Park Ave, Bandra', '400002', 'Mumbai', 'Online', 'Online Payment', 'TXN12345', 'Delivered'],
      [yesterday, 'Rohit Verma', '+91 9876543222', 'rohit@example.com', '789 Lake Blvd, Worli', '400006', 'Mumbai', 'Online', 'Cash on Delivery', '', 'Processing']
    ];
    
    const orderItems = [
      // Format: OrderIndex, ItemIndex, Quantity, Discount
      [0, 0, 2, 0],  // Order 1, Item 1, Qty 2, Discount 0%
      [0, 2, 1, 0],  // Order 1, Item 3, Qty 1, Discount 0%
      [1, 1, 1, 5],  // Order 2, Item 2, Qty 1, Discount 5%
      [1, 3, 2, 0],  // Order 2, Item 4, Qty 2, Discount 0%
      [2, 4, 1, 10]  // Order 3, Item 5, Qty 1, Discount 10%
    ];
    
    // Create orders
    const orderIds = [];
    orders.forEach((order, index) => {
      lastOrderNumber++;
      const orderId = 'ORD' + lastOrderNumber;
      orderIds.push(orderId);
      
      // Calculate order totals
      let subtotal = 0;
      let discount = 0;
      let tax = 0;
      let deliveryCharge = 30;
      
      // Calculate subtotal and discount based on order items
      const orderItemsList = orderItems.filter(item => item[0] === index);
      orderItemsList.forEach(item => {
        const menuItem = items[item[1]];
        const itemPrice = menuItem.price * item[2];
        subtotal += itemPrice;
        
        // Calculate discount
        if (item[3] > 0) {
          discount += (itemPrice * item[3] / 100);
        } else if (menuItem.discount > 0) {
          discount += (itemPrice * menuItem.discount / 100);
        }
      });
      
      // Calculate tax
      const discountedSubtotal = subtotal - discount;
      const tax1Rate = 5; // Assume 5% for sample data
      const tax2Rate = 5; // Assume 5% for sample data
      tax = (discountedSubtotal * (tax1Rate + tax2Rate) / 100);
      
      // Calculate total
      const totalAmount = subtotal - discount + tax + deliveryCharge;
      
      ordersSheet.appendRow([
        generateUniqueId(),   // ID
        orderId,             // OrderID
        order[0],            // OrderDate
        order[1],            // CustomerName
        order[2],            // CustomerMobile
        order[3],            // CustomerEmail
        order[4],            // DeliveryAddress
        order[5],            // PIN
        order[6],            // City
        order[7],            // OrderType
        order[8],            // PaymentMethod
        order[9],            // TransactionID
        subtotal,            // Subtotal
        discount,            // Discount
        tax,                 // Tax
        deliveryCharge,      // DeliveryCharge
        totalAmount,         // TotalAmount
        '',                  // Driver
        '',                  // Vehicle
        '',                  // KMRun
        order[10],           // Status
        now,                 // Created
        now                  // Modified
      ]);
    });
    
    // Create order items
    orderItems.forEach(item => {
      const orderId = orderIds[item[0]];
      const menuItem = items[item[1]];
      const quantity = item[2];
      const discountPercent = item[3] > 0 ? item[3] : menuItem.discount;
      const price = menuItem.price;
      const total = price * quantity * (1 - discountPercent / 100);
      
      orderItemsSheet.appendRow([
        generateUniqueId(),    // ID
        orderId,              // OrderID
        menuItem.id,          // ItemID
        menuItem.name,        // ItemName
        price,                // Price
        quantity,             // Quantity
        discountPercent,      // Discount
        total                 // Total
      ]);
    });
    
    // Update last order number in settings
    for (let i = 1; i < settingsData.length; i++) {
      if (settingsData[i][0] === 'LastOrderNumber') {
        settingsSheet.getRange(i + 1, 2).setValue(lastOrderNumber.toString());
        break;
      }
    }
  }
}

/**
 * Create sample invoices and invoice items
 */
function createSampleInvoices() {
  const invoicesSheet = spreadsheet.getSheetByName(CONFIG.SHEETS.INVOICES);
  const invoiceItemsSheet = spreadsheet.getSheetByName(CONFIG.SHEETS.INVOICE_ITEMS);
  
  // Check if invoices already exist
  if (invoicesSheet.getLastRow() <= 1) {
    // Get orders data
    const orders = getOrders();
    if (!orders || orders.length === 0) return;
    
    // Get order items data
    const orderItems = getOrderItems();
    if (!orderItems || orderItems.length === 0) return;
    
    // Get settings data
    const settingsSheet = spreadsheet.getSheetByName(CONFIG.SHEETS.SETTINGS);
    const settingsData = settingsSheet.getDataRange().getValues();
    let lastInvoiceNumber = 1000;
    
    // Find lastInvoiceNumber setting
    for (let i = 1; i < settingsData.length; i++) {
      if (settingsData[i][0] === 'LastInvoiceNumber') {
        lastInvoiceNumber = parseInt(settingsData[i][1]);
        break;
      }
    }
    
    const now = new Date();
    
    // Create invoice from the delivered order (order index 1)
    const deliveredOrder = orders.find(order => order.status === 'Delivered');
    if (deliveredOrder) {
      lastInvoiceNumber++;
      const invoiceNumber = 'INV' + lastInvoiceNumber;
      
      // Get order items for this order
      const orderItemsList = orderItems.filter(item => item.orderId === deliveredOrder.orderId);
      
      // Create invoice
      const invoiceId = generateUniqueId();
      invoicesSheet.appendRow([
        invoiceId,              // ID
        invoiceNumber,          // InvoiceNumber
        now,                    // Date
        deliveredOrder.orderId, // OrderID
        deliveredOrder.customerName,       // CustomerName
        deliveredOrder.customerMobile,     // CustomerMobile
        deliveredOrder.customerEmail,      // CustomerEmail
        deliveredOrder.deliveryAddress,    // CustomerAddress
        deliveredOrder.pin,                // CustomerPIN
        deliveredOrder.subtotal,           // Subtotal
        deliveredOrder.discount,           // Discount
        deliveredOrder.tax,                // Tax
        deliveredOrder.deliveryCharge,     // DeliveryCharge
        deliveredOrder.totalAmount,        // Total
        deliveredOrder.paymentMethod,      // PaymentMethod
        deliveredOrder.transactionId,      // TransactionID
        'Paid',                 // Status
        '',                     // Driver
        '',                     // Vehicle
        '',                     // KMRun
        now,                    // Created
        now                     // Modified
      ]);
      
      // Create invoice items
      orderItemsList.forEach(item => {
        invoiceItemsSheet.appendRow([
          generateUniqueId(),    // ID
          invoiceId,            // InvoiceID
          item.itemId,          // ItemID
          item.itemName,        // ItemName
          item.price,           // Price
          item.quantity,        // Quantity
          item.discount,        // Discount
          item.total            // Total
        ]);
      });
      
      // Update last invoice number in settings
      for (let i = 1; i < settingsData.length; i++) {
        if (settingsData[i][0] === 'LastInvoiceNumber') {
          settingsSheet.getRange(i + 1, 2).setValue(lastInvoiceNumber.toString());
          break;
        }
      }
    }
  }
}

/* ---------------------- Helper Functions ---------------------- */

/**
 * Generate a unique ID
 * @return {String} A unique ID
 */
function generateUniqueId() {
  return Utilities.getUuid();
}

/**
 * Get the index of a column by name in a sheet
 * @param {Sheet} sheet - The sheet to search in
 * @param {String} columnName - The name of the column to find
 * @return {Number} The index of the column (1-based), or -1 if not found
 */
function getColumnIndexByName(sheet, columnName) {
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  return headers.indexOf(columnName) + 1;
}

/**
 * Get the value of a setting from the Settings sheet
 * @param {String} settingName - The name of the setting to get
 * @return {String} The value of the setting, or null if not found
 */
function getSetting(settingName) {
  const sheet = spreadsheet.getSheetByName(CONFIG.SHEETS.SETTINGS);
  const data = sheet.getDataRange().getValues();
  
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === settingName) {
      return data[i][1];
    }
  }
  
  return null;
}

/**
 * Update a setting in the Settings sheet
 * @param {String} settingName - The name of the setting to update
 * @param {String} value - The new value for the setting
 * @return {Boolean} True if the setting was updated, false otherwise
 */
function updateSetting(settingName, value) {
  const sheet = spreadsheet.getSheetByName(CONFIG.SHEETS.SETTINGS);
  const data = sheet.getDataRange().getValues();
  
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === settingName) {
      sheet.getRange(i + 1, 2).setValue(value);
      return true;
    }
  }
  
  return false;
}

/**
 * Convert a row of data to an object using the headers as keys
 * @param {Array} headers - The header row
 * @param {Array} row - The data row
 * @return {Object} An object with properties based on the headers
 */
function rowToObject(headers, row) {
  const obj = {};
  
  headers.forEach((header, index) => {
    obj[header] = row[index];
  });
  
  return obj;
}

/**
 * Convert sheet data to an array of objects
 * @param {String} sheetName - The name of the sheet
 * @param {Boolean} skipFirst - Whether to skip the first row (headers)
 * @return {Array} An array of objects representing the data
 */
function sheetToObjects(sheetName, skipFirst = true) {
  const sheet = spreadsheet.getSheetByName(sheetName);
  const data = sheet.getDataRange().getValues();
  
  if (data.length <= 1) {
    return [];
  }
  
  const headers = data[0];
  const objects = [];
  
  const startRow = skipFirst ? 1 : 0;
  
  for (let i = startRow; i < data.length; i++) {
    objects.push(rowToObject(headers, data[i]));
  }
  
  return objects;
}

/* ---------------------- Authentication Functions ---------------------- */

/**
 * Check if a user is logged in
 * @return {Object} Response object with success status and user data if logged in
 */
function checkLoginStatus(sessionToken) {
  if (!sessionToken) {
    return { success: false };
  }

  const cache = CacheService.getScriptCache();
  const userId = cache.get(sessionToken);

  if (userId) {
    return { success: true, userId: userId };
  }

  return { success: false };
}


/**
 * Log in a user
 * @param {String} username - The username
 * @param {String} password - The password
 * @return {Object} Response object with success status and user data if successful
 */
function loginUser(username, password) {
  const sheet = spreadsheet.getSheetByName(CONFIG.SHEETS.USERS);
  const data = sheet.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    if (data[i][1] === username && data[i][2] === password) {
      const sessionToken = Utilities.getUuid();

      // Store token with 2 hour expiry (7200 seconds)
      const cache = CacheService.getScriptCache();
      cache.put(sessionToken, data[i][0], 7200); // Store user ID or session flag

      // Get currency symbol
      let currencySymbol = '₹'; // default
      const settingsSheet = spreadsheet.getSheetByName(CONFIG.SHEETS.SETTINGS);
      const settingsData = settingsSheet.getDataRange().getValues();
      for (let j = 1; j < settingsData.length; j++) {
        if (settingsData[j][0] === 'CurrencySymbol') {
          currencySymbol = settingsData[j][1];
          break;
        }
      }

      let minimumOrderValue = 1; // default
      for (let j = 1; j < settingsData.length; j++) {
        if (settingsData[j][0] === 'MinimumOrderValue') {
          minimumOrderValue = settingsData[j][1];
          break;
        }
      }
      return JSON.stringify({
        success: true,
        user: {
          sessionToken: sessionToken,
          id: data[i][0],
          username: data[i][1],
          name: data[i][3],
          role: data[i][4],
          email: data[i][5],
          currencySymbol: currencySymbol,
          minimumOrderValue : minimumOrderValue
        }
      });
    }
  }

  return {
    success: false,
    message: 'Invalid username or password'
  };
}


/**
 * Log out the current user
 * @return {Object} Response object with success status
 */
function logoutUser(sessionToken) {
  const cache = CacheService.getScriptCache();
  if (sessionToken) {
    cache.remove(sessionToken);
  }

  return {
    success: true
  };
}


/* ---------------------- Dashboard Functions ---------------------- */

/**
 * Get data for the dashboard
 * @return {Object} Dashboard data object
 */
function getDashboardData() {
  const now = new Date();
  const today = new Date(now.getFullYear(), now.getMonth(), now.getDate());
  
  // Get all orders
  const orders = getOrders();
  
  // Count orders today
  const ordersToday = orders.filter(order => {
    const orderDate = new Date(order.orderDate);
    return orderDate >= today;
  }).length;
  
  // Calculate revenue today
  const revenueToday = orders
    .filter(order => {
      const orderDate = new Date(order.orderDate);
      return orderDate >= today;
    })
    .reduce((sum, order) => sum + order.totalAmount, 0);
  
  // Count active deliveries
  const activeDeliveries = orders.filter(order => order.status === 'Out for Delivery').length;
  
  // Count pending orders
  const pendingOrders = orders.filter(order => order.status === 'Pending').length;
  
  // Get recent orders (top 5)
  const recentOrders = orders
    .sort((a, b) => new Date(b.orderDate) - new Date(a.orderDate))
    .slice(0, 5)
    .map(order => ({
      orderId: order.orderId,
      customerName: order.customerName,
      totalAmount: order.totalAmount,
      status: order.status
    }));
  
  // Get top selling items
  const orderItems = getOrderItems();
  const itemCounts = {};
  
  orderItems.forEach(item => {
    if (!itemCounts[item.itemId]) {
      itemCounts[item.itemId] = {
        name: item.itemName,
        count: 0,
        total: 0
      };
    }
    
    itemCounts[item.itemId].count += item.quantity;
    itemCounts[item.itemId].total += item.total;
  });
  
  const sortedItems = Object.keys(itemCounts)
    .map(itemId => ({
      id: itemId,
      name: itemCounts[itemId].name,
      orderCount: itemCounts[itemId].count,
      total: itemCounts[itemId].total
    }))
    .sort((a, b) => b.orderCount - a.orderCount);
  
  // Get item details for top items
  const items = getItems();

  const topItems = sortedItems.slice(0, 5).map(item => {
  const itemDetail = items.find(i => i.ID === item.id) || {};
  
    return {
      id: item.id,
      name: itemDetail.Name || item.name || 'Unknown',
      category: itemDetail.Category || 'Unknown',
      price: itemDetail.Price || 0,
      orderCount: item.orderCount
    };
  });


  
  return JSON.stringify({
    ordersToday,
    revenueToday,
    activeDeliveries,
    pendingOrders,
    recentOrders,
    topItems
  });
}

/* ---------------------- Item Management Functions ---------------------- */

/**
 * Get all items
 * @return {Array} Array of item objects
 */
function getItems() {

  return sheetToObjects(CONFIG.SHEETS.ITEMS);
}

function getItemsHtml() {
  return JSON.stringify(sheetToObjects(CONFIG.SHEETS.ITEMS));
}
/**
 * Get a single item by ID
 * @param {String} itemId - The ID of the item
 * @return {Object|null} The item object, or null if not found
 */
function getItemById(itemId) {
  const items = getItems();
  return items.find(item => item.ID === itemId) || null;
}

/**
 * Get all active items for the menu
 * @return {Object} Object containing items and categories
 */
function getMenuItems() {
  const items = getItems();
  
  // Filter active items only
  const activeItems = items
    .filter(item => item.Status === 'Active')
    .map(item => ({
      id: item.ID,
      name: item.Name,
      category: item.Category,
      price: item.Price,
      discount: item.Discount,
      minOrder: item.MinOrder,
      deliveryCharge: item.DeliveryCharge,
      tax1: item.Tax1,
      tax2: item.Tax2,
      description: item.Description,
      imageUrl: item.ImageUrl,
      
    }));
  
  // Get unique categories
  const categories = [...new Set(activeItems.map(item => item.category))];
  
  return {
    items: activeItems,
    categories: categories
  };
}

/**
 * Search for menu items by name or category
 * @param {String} searchTerm - The search term
 * @return {Object} Object containing items and categories
 */
function searchMenuItems(searchTerm) {
  const menuData = getMenuItems();
  
  if (!searchTerm) {
    return menuData;
  }
  
  const searchTermLower = searchTerm.toLowerCase();
  
  // Filter items by search term
  const filteredItems = menuData.items.filter(item => 
    item.name.toLowerCase().includes(searchTermLower) || 
    item.category.toLowerCase().includes(searchTermLower) ||
    item.description.toLowerCase().includes(searchTermLower)
  );
  
  return {
    items: filteredItems,
    categories: menuData.categories
  };
}

/**
 * Get featured items for the home page
 * @return {Array} Array of featured item objects
 */
function getFeaturedItems() {
  const menuData = getMenuItems();
  
  // Get random 6 items as featured items
  const items = menuData.items;
  
  if (items.length <= 6) {
    return items;
  }
  
  // Create a new array and shuffle it
  const shuffled = [...items];
  for (let i = shuffled.length - 1; i > 0; i--) {
    const j = Math.floor(Math.random() * (i + 1));
    [shuffled[i], shuffled[j]] = [shuffled[j], shuffled[i]];
  }
  
  return shuffled.slice(0, 6);
}

/**
 * Filter items based on search term and category
 * @param {String} searchTerm - The search term
 * @param {String} category - The category to filter by
 * @return {Array} Array of filtered item objects
 */
function filterItems(searchTerm, category) {
  const items = getItems();
  
  if (!searchTerm && !category) {
    return items;
  }
  
  // Convert search term to lowercase for case-insensitive comparison
  const searchTermLower = searchTerm ? searchTerm.toLowerCase() : '';
  
  return items.filter(item => {
    // Apply category filter
    if (category && item.Category !== category) {
      return false;
    }
    
    // Apply search term filter if provided
    if (searchTermLower) {
      return (
        item.Name.toLowerCase().includes(searchTermLower) || 
        item.Category.toLowerCase().includes(searchTermLower) ||
        item.Description.toLowerCase().includes(searchTermLower)
      );
    }
    
    return true;
  });
}

/**
 * Get all item categories
 * @return {Array} Array of category names
 */
function getItemCategories() {
  const items = getItems();
  const categories = [...new Set(items.map(item => item.Category))];
  
  return categories.sort();
}

/**
 * Save an item (create or update)
 * @param {Object} item - The item object to save
 * @return {Object} Response object with success status and message
 */

function saveItem(item) {
  const sheet = spreadsheet.getSheetByName(CONFIG.SHEETS.ITEMS);
  const data = sheet.getDataRange().getValues();
  const headerRow = data[0];

  const matches = item.imageData.match(/^data:(.+?);base64,(.+)$/);

  // STEP 1: Upload new image if provided
  if (matches) {
    item.imageUrl = saveImageToDrive_(matches,item.name);
  }else{
    item.imageUrl=item.imageData;
  }

  if (item.oldimageId){
      DriveApp.getFileById(item.oldimageId).setTrashed(true); 
  }
  
  // STEP 2: Build object to write
  const itemData = {
    ID: item.id || generateUniqueId(),
    Name: item.name,
    Category: item.category,
    Price: item.price,
    Discount: item.discount,
    MinOrder: item.minOrder,
    DeliveryCharge: item.deliveryCharge,
    Tax1: item.tax1,
    Tax2: item.tax2,
    Description: item.description,
    ImageUrl: item.imageUrl,
    Status: item.status,
    Modified: new Date()
  };

  if (!item.id) {
    // New item — add Created date and append
    itemData.Created = new Date();
    const rowData = headerRow.map(header => itemData[header] || '');
    sheet.appendRow(rowData);

    return JSON.stringify({
      success: true,
      message: 'Item created successfully',
      item: itemData
    });
  } else {
    // Update existing item
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === item.id) {
        const rowIndex = i + 1;
        headerRow.forEach((header, columnIndex) => {
          if (header in itemData) {
            sheet.getRange(rowIndex, columnIndex + 1).setValue(itemData[header]);
          }
        });

        return JSON.stringify({
          success: true,
          message: 'Item updated successfully',
          item: itemData
        });
      }
    }

    return JSON.stringify({
      success: false,
      message: 'Item not found'
    });
  }
}


function saveImageToDrive_(matches, suggestedName) {
  const folderName = 'FoodExpressImages';
  const mimeType = matches[1];
  const bytes = Utilities.base64Decode(matches[2]);
  const blob = Utilities.newBlob(bytes, mimeType, `${suggestedName || 'image'}_${Date.now()}.jpg`);
  const folder = getOrCreateFolder_(folderName);
  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return `https://drive.google.com/thumbnail?id=${file.getId()}`;
}

function getOrCreateFolder_(name) {
  const folders = DriveApp.getFoldersByName(name);
  return folders.hasNext() ? folders.next() : DriveApp.createFolder(name);
}


/**
 * Delete an item
 * @param {String} itemId - The ID of the item to delete
 * @return {Object} Response object with success status and message
 */
function deleteItem(itemId) {
  const sheet = spreadsheet.getSheetByName(CONFIG.SHEETS.ITEMS);
  const data = sheet.getDataRange().getValues();
  
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === itemId) {
      // Found the item to delete - mark it as inactive instead of deleting
      const rowIndex = i + 1;
      const statusColumnIndex = getColumnIndexByName(sheet, 'Status');
      
      if (statusColumnIndex > 0) {
        sheet.getRange(rowIndex, statusColumnIndex).setValue('Inactive');
      }
      
      return {
        success: true,
        message: 'Item deleted successfully'
      };
    }
  }
  
  return {
    success: false,
    message: 'Item not found'
  };
}

/* ---------------------- Employee Management Functions ---------------------- */

/**
 * Get all employees
 * @return {Array} Array of employee objects
 */
function getEmployeesHtml() {
  return JSON.stringify(sheetToObjects(CONFIG.SHEETS.EMPLOYEES));
}

function getEmployees() {
  return sheetToObjects(CONFIG.SHEETS.EMPLOYEES);
}

/**
 * Get all active delivery staff (drivers)
 * @return {Array} Array of driver objects
 */
function getDrivers() {
  const employees = getEmployees();
  
  // Filter employees in the Delivery department
  const drivers = employees
    .filter(emp => emp.Department === 'Delivery' && emp.Status === 'Active')
    .map(emp => ({
      id: emp.ID,
      name: emp.Name,
      mobile: emp.Mobile
    }));
  
  return drivers;
}

/**
 * Filter employees based on search term and department
 * @param {String} searchTerm - The search term
 * @param {String} department - The department to filter by
 * @return {Array} Array of filtered employee objects
 */

function filterEmployeesHtml(searchTerm, department){
  return JSON.stringify(filterEmployees(searchTerm, department));
}
function filterEmployees(searchTerm, department) {
  const employees = getEmployees();

  if (!searchTerm && !department) {
    return employees;
  }

  const searchTermLower = searchTerm ? searchTerm.toLowerCase() : '';

  return employees.filter(emp => {
    // Filter by department if provided
    if (department && emp.Department !== department) {
      return false;
    }

    // Filter by search term if provided
    if (searchTermLower) {
      return (
        String(emp.Mobile || '').toLowerCase().includes(searchTermLower) ||
        (emp.Name && emp.Name.toLowerCase().includes(searchTermLower)) ||
        (emp.Department && emp.Department.toLowerCase().includes(searchTermLower))
      );
    }

    return true;
  });
}


/**
 * Get all departments
 * @return {Array} Array of department names
 */
function getDepartments() {
  const employees = getEmployees();
  const departments = [...new Set(employees.map(emp => emp.Department))];
  
  return departments.sort();
}

/**
 * Save an employee (create or update)
 * @param {Object} employee - The employee object to save
 * @return {Object} Response object with success status and message
 */
function saveEmployeeHtml(employee) {
  return JSON.stringify(saveEmployee(employee));
}
function saveEmployee(employee) {
  const sheet = spreadsheet.getSheetByName(CONFIG.SHEETS.EMPLOYEES);
  const data = sheet.getDataRange().getValues();
  const headerRow = data[0];
  
  // Map JS object keys to sheet column names
  const employeeData = {
    ID: employee.id || generateUniqueId(),
    Name: employee.name,
    Department: employee.department,
    Salary: employee.salary,
    Mobile: employee.mobile,
    IdDetails: employee.idDetails,
    ProfilePic: employee.profilePic,
    Status: 'Active',
    Modified: new Date()
  };
  
  // Check if this is a new employee or an update
  if (!employee.id) {
    // New employee - append to sheet
    employeeData.Created = new Date();
    
    const rowData = headerRow.map(header => employeeData[header] || '');
    sheet.appendRow(rowData);
    
    return {
      success: true,
      message: 'Employee created successfully',
      employee: employeeData
    };
  } else {
    // Update existing employee
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === employee.id) {
        // Found the employee to update
        const rowIndex = i + 1;
        
        headerRow.forEach((header, columnIndex) => {
          if (header in employeeData) {
            sheet.getRange(rowIndex, columnIndex + 1).setValue(employeeData[header]);
          }
        });
        
        return {
          success: true,
          message: 'Employee updated successfully',
          employee: employeeData
        };
      }
    }
    
    return {
      success: false,
      message: 'Employee not found'
    };
  }
}

/**
 * Delete an employee
 * @param {String} employeeId - The ID of the employee to delete
 * @return {Object} Response object with success status and message
 */
function deleteEmployee(employeeId) {
  const sheet = spreadsheet.getSheetByName(CONFIG.SHEETS.EMPLOYEES);
  const data = sheet.getDataRange().getValues();
  
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === employeeId) {
      // Found the employee to delete - mark as inactive instead of deleting
      const rowIndex = i + 1;
      const statusColumnIndex = getColumnIndexByName(sheet, 'Status');
      
      if (statusColumnIndex > 0) {
        sheet.getRange(rowIndex, statusColumnIndex).setValue('Inactive');
      }
      
      return {
        success: true,
        message: 'Employee deleted successfully'
      };
    }
  }
  
  return {
    success: false,
    message: 'Employee not found'
  };
}

/* ---------------------- Vehicle Management Functions ---------------------- */

/**
 * Get all vehicles
 * @return {Array} Array of vehicle objects
 */
function getVehicles() {
  const vehicles = sheetToObjects(CONFIG.SHEETS.VEHICLES);
  
  // Filter active vehicles only and map to simplified objects
  return vehicles
    .filter(vehicle => vehicle.Status === 'Active')
    .map(vehicle => ({
      id: vehicle.ID,
      name: vehicle.Name,
      number: vehicle.Number,
      km: vehicle.KM,
      details: vehicle.Details
    }));
}

/**
 * Filter vehicles based on search term
 * @param {String} searchTerm - The search term
 * @return {Array} Array of filtered vehicle objects
 */
function filterVehicles(searchTerm) {
  const vehicles = getVehicles();
  
  if (!searchTerm) {
    return vehicles;
  }
  
  // Convert search term to lowercase for case-insensitive comparison
  const searchTermLower = searchTerm.toLowerCase();
  
  return vehicles.filter(vehicle => (
    vehicle.name.toLowerCase().includes(searchTermLower) || 
    vehicle.number.toLowerCase().includes(searchTermLower) ||
    (vehicle.details && vehicle.details.toLowerCase().includes(searchTermLower))
  ));
}

/**
 * Save a vehicle (create or update)
 * @param {Object} vehicle - The vehicle object to save
 * @return {Object} Response object with success status and message
 */
function saveVehicleHtml(vehicle) {
  return JSON.stringify(saveVehicle(vehicle));
}
function saveVehicle(vehicle) {
  const sheet = spreadsheet.getSheetByName(CONFIG.SHEETS.VEHICLES);
  const data = sheet.getDataRange().getValues();
  const headerRow = data[0];
  
  // Map JS object keys to sheet column names
  const vehicleData = {
    ID: vehicle.id || generateUniqueId(),
    Name: vehicle.name,
    Number: vehicle.number,
    KM: vehicle.km,
    Details: vehicle.details,
    Status: 'Active',
    Modified: new Date()
  };
  
  // Check if this is a new vehicle or an update
  if (!vehicle.id) {
    // New vehicle - append to sheet
    vehicleData.Created = new Date();
    
    const rowData = headerRow.map(header => vehicleData[header] || '');
    sheet.appendRow(rowData);
    
    return {
      success: true,
      message: 'Vehicle created successfully',
      vehicle: vehicleData
    };
  } else {
    // Update existing vehicle
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === vehicle.id) {
        // Found the vehicle to update
        const rowIndex = i + 1;
        
        headerRow.forEach((header, columnIndex) => {
          if (header in vehicleData) {
            sheet.getRange(rowIndex, columnIndex + 1).setValue(vehicleData[header]);
          }
        });
        
        return {
          success: true,
          message: 'Vehicle updated successfully',
          vehicle: vehicleData
        };
      }
    }
    
    return {
      success: false,
      message: 'Vehicle not found'
    };
  }
}

/**
 * Delete a vehicle
 * @param {String} vehicleId - The ID of the vehicle to delete
 * @return {Object} Response object with success status and message
 */
function deleteVehicle(vehicleId) {
  const sheet = spreadsheet.getSheetByName(CONFIG.SHEETS.VEHICLES);
  const data = sheet.getDataRange().getValues();
  
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === vehicleId) {
      // Found the vehicle to delete - mark as inactive instead of deleting
      const rowIndex = i + 1;
      const statusColumnIndex = getColumnIndexByName(sheet, 'Status');
      
      if (statusColumnIndex > 0) {
        sheet.getRange(rowIndex, statusColumnIndex).setValue('Inactive');
      }
      
      return {
        success: true,
        message: 'Vehicle deleted successfully'
      };
    }
  }
  
  return {
    success: false,
    message: 'Vehicle not found'
  };
}

/* ---------------------- Expense Management Functions ---------------------- */

/**
 * Get all expenses, optionally filtered by category and month
 * @param {String} category - The category to filter by
 * @param {String} month - The month to filter by (YYYY-MM format)
 * @return {Object} Object containing expenses and categories
 */
function getExpensesHtml(category, month) {
  return JSON.stringify(getExpenses(category, month));
}

function getExpenses(category, month) {
  const expenses = sheetToObjects(CONFIG.SHEETS.EXPENSES);
  let filteredExpenses = expenses;
  
  // Apply filters if provided
  if (category) {
    filteredExpenses = filteredExpenses.filter(expense => expense.Category === category);
  }
  
  if (month) {
    const [year, monthNum] = month.split('-').map(Number);
    filteredExpenses = filteredExpenses.filter(expense => {
      const expenseDate = new Date(expense.Date);
      return expenseDate.getFullYear() === year && expenseDate.getMonth() === monthNum - 1;
    });
  }
  
  // Get unique categories
  const categories = [...new Set(expenses.map(expense => expense.Category))];
  
  return {
    expenses: filteredExpenses,
    categories: categories.sort()
  };
}

/**
 * Filter expenses based on search term, category, and month
 * @param {String} searchTerm - The search term
 * @param {String} category - The category to filter by
 * @param {String} month - The month to filter by (YYYY-MM format)
 * @return {Object} Object containing filtered expenses and categories
 */
function filterExpensesHtml(searchTerm, category, month) {
  return JSON.stringify(filterExpenses(searchTerm, category, month));
}
function filterExpenses(searchTerm, category, month) {
  const expensesData = getExpenses(category, month);
  
  if (!searchTerm) {
    return expensesData;
  }
  
  // Convert search term to lowercase for case-insensitive comparison
  const searchTermLower = searchTerm.toLowerCase();
  
  // Filter expenses by search term
  const filteredExpenses = expensesData.expenses.filter(expense => (
    expense.Description.toLowerCase().includes(searchTermLower) || 
    expense.Category.toLowerCase().includes(searchTermLower)
  ));
  
  return {
    expenses: filteredExpenses,
    categories: expensesData.categories
  };
}

/**
 * Save an expense (create or update)
 * @param {Object} expense - The expense object to save
 * @return {Object} Response object with success status and message
 */
function saveExpenseHtml(expense) {
  return JSON.stringify(saveExpense(expense));
}
function saveExpense(expense) {
  const sheet = spreadsheet.getSheetByName(CONFIG.SHEETS.EXPENSES);
  const data = sheet.getDataRange().getValues();
  const headerRow = data[0];
  
  // Map JS object keys to sheet column names
  const expenseData = {
    ID: expense.id || generateUniqueId(),
    Date: new Date(expense.date),
    Category: expense.category,
    Description: expense.description,
    Amount: expense.amount,
    Modified: new Date()
  };
  
  // Check if this is a new expense or an update
  if (!expense.id) {
    // New expense - append to sheet
    expenseData.Created = new Date();
    
    const rowData = headerRow.map(header => expenseData[header] || '');
    sheet.appendRow(rowData);
    
    return {
      success: true,
      message: 'Expense created successfully',
      expense: expenseData
    };
  } else {
    // Update existing expense
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === expense.id) {
        // Found the expense to update
        const rowIndex = i + 1;
        
        headerRow.forEach((header, columnIndex) => {
          if (header in expenseData) {
            sheet.getRange(rowIndex, columnIndex + 1).setValue(expenseData[header]);
          }
        });
        
        return {
          success: true,
          message: 'Expense updated successfully',
          expense: expenseData
        };
      }
    }
    
    return {
      success: false,
      message: 'Expense not found'
    };
  }
}

/**
 * Delete an expense
 * @param {String} expenseId - The ID of the expense to delete
 * @return {Object} Response object with success status and message
 */
function deleteExpense(expenseId) {
  const sheet = spreadsheet.getSheetByName(CONFIG.SHEETS.EXPENSES);
  const data = sheet.getDataRange().getValues();
  
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === expenseId) {
      // Found the expense to delete - actually delete the row
      sheet.deleteRow(i + 1);
      
      return {
        success: true,
        message: 'Expense deleted successfully'
      };
    }
  }
  
  return {
    success: false,
    message: 'Expense not found'
  };
}

/* ---------------------- Order Management Functions ---------------------- */

/**
 * Get all orders
 * @return {Array} Array of order objects
 */
function getOrdersHtml(status = '', date = ''){
  return JSON.stringify(getOrders(status , date) )
}
function getOrders(status = '', date = '') {
  const sheetData = sheetToObjects(CONFIG.SHEETS.ORDERS);
  let orders = sheetData.map(order => ({
    id: order.ID,
    orderId: order.OrderID,
    orderDate: order.OrderDate,
    customerName: order.CustomerName,
    customerMobile: order.CustomerMobile,
    customerEmail: order.CustomerEmail,
    deliveryAddress: order.DeliveryAddress,
    pin: order.PIN,
    city: order.City,
    orderType: order.OrderType,
    paymentMethod: order.PaymentMethod,
    transactionId: order.TransactionID,
    subtotal: order.Subtotal,
    discount: order.Discount,
    tax: order.Tax,
    deliveryCharge: order.DeliveryCharge,
    totalAmount: order.TotalAmount,
    driver: order.Driver,
    vehicle: order.Vehicle,
    kmRun: order.KMRun,
    status: order.Status,
    created: order.Created,
    modified: order.Modified
  }));
  
  // Apply filters if provided
  if (status) {
    orders = orders.filter(order => order.status === status);
  }
  
  if (date) {
    const filterDate = new Date(date);
    orders = orders.filter(order => {
      const orderDate = new Date(order.orderDate);
      return (
        orderDate.getFullYear() === filterDate.getFullYear() &&
        orderDate.getMonth() === filterDate.getMonth() &&
        orderDate.getDate() === filterDate.getDate()
      );
    });
  }
  
  return orders;
}

/**
 * Get pending orders (for invoice creation)
 * @return {Array} Array of pending order objects
 */
function getPendingOrdersHtml() {
  return JSON.stringify(getPendingOrders());
}

function getPendingOrders() {
  const orders = getOrders();
  
  // Filter orders that are delivered or processing but not yet invoiced
  const invoices = getInvoices();
  const invoicedOrderIds = invoices.map(invoice => invoice.orderId);
  
  return orders
    .filter(order => 
      (order.status === 'Delivered' || order.status === 'Processing') && 
      !invoicedOrderIds.includes(order.orderId)
    )
    .map(order => ({
      orderId: order.orderId,
      customerName: order.customerName,
      totalAmount: order.totalAmount
    }));
}

/**
 * Get all order items
 * @return {Array} Array of order item objects
 */
function getOrderItems() {
  const sheetData = sheetToObjects(CONFIG.SHEETS.ORDER_ITEMS);
  
  return sheetData.map(item => ({
    id: item.ID,
    orderId: item.OrderID,
    itemId: item.ItemID,
    itemName: item.ItemName,
    price: item.Price,
    quantity: item.Quantity,
    discount: item.Discount,
    total: item.Total
  }));
}

/**
 * Get order details including items
 * @param {String} orderId - The order ID
 * @return {Object} Object containing order details and items
 */

function getOrderDetailsHtml(orderId){
  return JSON.stringify(getOrderDetails(orderId));
}
function getOrderDetails(orderId) {
  const orders = getOrders();
  const order = orders.find(o => o.orderId === orderId);
  
  if (!order) {
    return {
      success: false,
      message: 'Order not found'
    };
  }
  
  // Get order items
  const allOrderItems = getOrderItems();
  const items = allOrderItems.filter(item => item.orderId === orderId);
  
  return {
    success: true,
    order: {
      ...order,
      items: items
    }
  };
}

/**
 * Filter orders based on search term, status, and date
 * @param {String} searchTerm - The search term
 * @param {String} status - The status to filter by
 * @param {String} date - The date to filter by (YYYY-MM-DD format)
 * @return {Array} Array of filtered order objects
 */
function filterOrdersHtml(searchTerm, status, date) {
  return JSON.stringify(filterOrders(searchTerm, status, date));
}


function filterOrders(searchTerm, status, date) {
  const orders = getOrders(status, date);
  
  if (!searchTerm) {
    return orders;
  }
  
  // Convert search term to lowercase for case-insensitive comparison
  const searchTermLower = searchTerm.toLowerCase();
  
  return orders.filter(order => (
    String(order.orderId || '').toLowerCase().includes(searchTermLower) ||
    String(order.customerName || '').toLowerCase().includes(searchTermLower) ||
    String(order.customerMobile || '').toLowerCase().includes(searchTermLower) ||
    String(order.customerEmail || '').toLowerCase().includes(searchTermLower)
  ));


}

function getMinimumOrderCurrSymbol() {
  const settingsSheet = spreadsheet.getSheetByName(CONFIG.SHEETS.SETTINGS);
  const settingsData = settingsSheet.getDataRange().getValues();

  let currencySymbol = "₹";
  let minimumOrderValue = 1;

  for (let i = 1; i < settingsData.length; i++) {
    if (settingsData[i][0] === 'CurrencySymbol') {
      currencySymbol = settingsData[i][1];
    } else if (settingsData[i][0] === 'MinimumOrderValue') {
      minimumOrderValue = parseInt(settingsData[i][1]);
    }
  }

  return {
    currencySymbol: currencySymbol,
    minimumOrderValue: minimumOrderValue
  };
}

/**
 * Update an order
 * @param {Object} orderUpdate - The order update object
 * @return {Object} Response object with success status and message
 */
function updateOrder(orderUpdate) {
  const sheet = spreadsheet.getSheetByName(CONFIG.SHEETS.ORDERS);
  const data = sheet.getDataRange().getValues();
  const headerRow = data[0];
  
  // Find the order ID column index
  const orderIdColumnIndex = headerRow.indexOf('OrderID');
  
  if (orderIdColumnIndex === -1) {
    return {
      success: false,
      message: 'Order ID column not found in sheet'
    };
  }
  
  // Find the order row
  let orderRowIndex = -1;
  for (let i = 1; i < data.length; i++) {
    if (data[i][orderIdColumnIndex] === orderUpdate.orderId) {
      orderRowIndex = i;
      break;
    }
  }
  
  if (orderRowIndex === -1) {
    return {
      success: false,
      message: 'Order not found'
    };
  }
  
  // Update order fields
  const rowIndex = orderRowIndex + 1;
  const columnMapping = {
    'Driver': orderUpdate.driver,
    'Vehicle': orderUpdate.vehicle,
    'KMRun': orderUpdate.kmRun,
    'Discount': orderUpdate.discount,
    'Tax': orderUpdate.tax,
    'Modified': new Date()
  };
  
  // Update each column
  Object.keys(columnMapping).forEach(columnName => {
    const columnIndex = headerRow.indexOf(columnName);
    if (columnIndex !== -1 && columnMapping[columnName] !== undefined) {
      sheet.getRange(rowIndex, columnIndex + 1).setValue(columnMapping[columnName]);
    }
  });
  
  // Recalculate total amount
  const subtotalColumnIndex = headerRow.indexOf('Subtotal');
  const discountColumnIndex = headerRow.indexOf('Discount');
  const taxColumnIndex = headerRow.indexOf('Tax');
  const deliveryChargeColumnIndex = headerRow.indexOf('DeliveryCharge');
  const totalAmountColumnIndex = headerRow.indexOf('TotalAmount');
  
  if (subtotalColumnIndex !== -1 && discountColumnIndex !== -1 && 
      taxColumnIndex !== -1 && deliveryChargeColumnIndex !== -1 && 
      totalAmountColumnIndex !== -1) {
    const subtotal = data[orderRowIndex][subtotalColumnIndex];
    const discount = orderUpdate.discount;
    const tax = orderUpdate.tax;
    const deliveryCharge = data[orderRowIndex][deliveryChargeColumnIndex];
    
    const totalAmount = subtotal - discount + tax + deliveryCharge;
    sheet.getRange(rowIndex, totalAmountColumnIndex + 1).setValue(totalAmount);
  }
  
  return {
    success: true,
    message: 'Order updated successfully'
  };
}

/**
 * Change order status
 * @param {String} orderId - The order ID
 * @param {String} status - The new status
 * @return {Object} Response object with success status and message
 */
function changeOrderStatus(orderId, status) {
  const sheet = spreadsheet.getSheetByName(CONFIG.SHEETS.ORDERS);
  const data = sheet.getDataRange().getValues();
  const headerRow = data[0];
  
  // Find the order ID column index
  const orderIdColumnIndex = headerRow.indexOf('OrderID');
  
  if (orderIdColumnIndex === -1) {
    return {
      success: false,
      message: 'Order ID column not found in sheet'
    };
  }
  
  // Find the status column index
  const statusColumnIndex = headerRow.indexOf('Status');
  
  if (statusColumnIndex === -1) {
    return {
      success: false,
      message: 'Status column not found in sheet'
    };
  }
  
  // Find the order row
  let orderRowIndex = -1;
  for (let i = 1; i < data.length; i++) {
    if (data[i][orderIdColumnIndex] === orderId) {
      orderRowIndex = i;
      break;
    }
  }
  
  if (orderRowIndex === -1) {
    return {
      success: false,
      message: 'Order not found'
    };
  }
  
  // Update status
  const rowIndex = orderRowIndex + 1;
  sheet.getRange(rowIndex, statusColumnIndex + 1).setValue(status);
  
  // Update modified date
  const modifiedColumnIndex = headerRow.indexOf('Modified');
  if (modifiedColumnIndex !== -1) {
    sheet.getRange(rowIndex, modifiedColumnIndex + 1).setValue(new Date());
  }
  
  return {
    success: true,
    message: 'Order status updated successfully'
  };
}

/**
 * Place a new order
 * @param {Object} order - The order object
 * @return {Object} Response object with success status, message, and order ID
 */
function placeOrder(order) {
  try {
    // Get settings data
    const settingsSheet = spreadsheet.getSheetByName(CONFIG.SHEETS.SETTINGS);
    const settingsData = settingsSheet.getDataRange().getValues();
    let lastOrderNumber = 1000;
    
    // Find lastOrderNumber setting
    for (let i = 1; i < settingsData.length; i++) {
      if (settingsData[i][0] === 'LastOrderNumber') {
        lastOrderNumber = parseInt(settingsData[i][1]);
        break;
      }
    }
    
    // Generate new order ID
    lastOrderNumber++;
    const orderId = 'ORD' + lastOrderNumber;
    
    // Create order
    const ordersSheet = spreadsheet.getSheetByName(CONFIG.SHEETS.ORDERS);
    const now = new Date();
    
    ordersSheet.appendRow([
      generateUniqueId(),       // ID
      orderId,                 // OrderID
      now,                     // OrderDate
      order.customer.name,     // CustomerName
      order.customer.mobile,   // CustomerMobile
      order.customer.email,    // CustomerEmail
      order.customer.address,  // DeliveryAddress
      order.customer.pin,      // PIN
      order.customer.city,     // City
      'Online',                // OrderType
      order.paymentMethod,     // PaymentMethod
      order.transactionId || '',// TransactionID
      order.subtotal,          // Subtotal
      order.discount,          // Discount
      order.tax,               // Tax
      order.deliveryCharge,    // DeliveryCharge
      order.total,             // TotalAmount
      '',                      // Driver
      '',                      // Vehicle
      '',                      // KMRun
      'Pending',               // Status
      now,                     // Created
      now                      // Modified
    ]);
    
    // Create order items
    const orderItemsSheet = spreadsheet.getSheetByName(CONFIG.SHEETS.ORDER_ITEMS);
    
    order.items.forEach(item => {
      orderItemsSheet.appendRow([
        generateUniqueId(),    // ID
        orderId,              // OrderID
        item.id,              // ItemID
        item.name,            // ItemName
        item.price,           // Price
        item.quantity,        // Quantity
        item.discount,        // Discount
        item.total            // Total
      ]);
    });
    
    // Update last order number in settings
    for (let i = 1; i < settingsData.length; i++) {
      if (settingsData[i][0] === 'LastOrderNumber') {
        settingsSheet.getRange(i + 1, 2).setValue(lastOrderNumber.toString());
        break;
      }
    }
    
    // Send confirmation email if email is provided
    if (order.customer.email) {
      sendOrderConfirmationEmail(orderId, order);
    }
    
    return {
      success: true,
      message: 'Order placed successfully',
      orderId: orderId
    };
  } catch (error) {
    Logger.log('Error placing order: ' + error.message);
    return {
      success: false,
      message: 'Error placing order: ' + error.message
    };
  }
}

/**
 * Send order confirmation email
 * @param {String} orderId - The order ID
 * @param {Object} order - The order object
 */
function sendOrderConfirmationEmail(orderId, order) {
  try {
    const restaurantName = getSetting('RestaurantName') || 'FoodExpress';
    const customerEmail = order.customer.email;
    const customerName = order.customer.name;
    
    // Create email subject
    const subject = `${restaurantName} - Order Confirmation #${orderId}`;
    
    // Create email body
    let body = `<html><body>`;
    body += `<h2>Thank you for your order, ${customerName}!</h2>`;
    body += `<p>Your order #${orderId} has been received and is being processed.</p>`;
    
    body += `<h3>Order Details:</h3>`;
    body += `<table border="0" cellpadding="5" style="border-collapse: collapse;">`;
    body += `<tr><th align="left">Item</th><th align="center">Quantity</th><th align="right">Price</th></tr>`;
    
    order.items.forEach(item => {
      body += `<tr>`;
      body += `<td>${item.name}</td>`;
      body += `<td align="center">${item.quantity}</td>`;
      body += `<td align="right">₹${item.total.toFixed(2)}</td>`;
      body += `</tr>`;
    });
    
    body += `</table>`;
    
    body += `<p><strong>Subtotal:</strong> ₹${order.subtotal.toFixed(2)}</p>`;
    if (order.discount > 0) {
      body += `<p><strong>Discount:</strong> ₹${order.discount.toFixed(2)}</p>`;
    }
    body += `<p><strong>Tax:</strong> ₹${order.tax.toFixed(2)}</p>`;
    body += `<p><strong>Delivery Charge:</strong> ₹${order.deliveryCharge.toFixed(2)}</p>`;
    body += `<p><strong>Total:</strong> ₹${order.total.toFixed(2)}</p>`;
    
    body += `<h3>Delivery Information:</h3>`;
    body += `<p>${order.customer.address}, ${order.customer.city} - ${order.customer.pin}</p>`;
    
    body += `<p>If you have any questions about your order, please contact us.</p>`;
    body += `<p>Regards,<br>${restaurantName} Team</p>`;
    body += `</body></html>`;
    
    // Send the email
    MailApp.sendEmail({
      to: customerEmail,
      subject: subject,
      htmlBody: body
    });
  } catch (error) {
    Logger.log('Error sending confirmation email: ' + error.message);
  }
}

/* ---------------------- Invoice Management Functions ---------------------- */

/**
 * Get all invoices
 * @param {String} date - The date to filter by (YYYY-MM-DD format)
 * @return {Array} Array of invoice objects
 */
function getInvouceHtml(date){
  return JSON.stringify(getInvoices(date));
}
function getInvoices(date = '') {
  const sheetData = sheetToObjects(CONFIG.SHEETS.INVOICES);
  let invoices = sheetData.map(invoice => ({
    id: invoice.ID,
    invoiceNumber: invoice.InvoiceNumber,
    date: invoice.Date,
    orderId: invoice.OrderID,
    customerName: invoice.CustomerName,
    customerMobile: invoice.CustomerMobile,
    customerEmail: invoice.CustomerEmail,
    customerAddress: invoice.CustomerAddress,
    customerPin: invoice.CustomerPIN,
    subtotal: invoice.Subtotal,
    discount: invoice.Discount,
    tax: invoice.Tax,
    deliveryCharge: invoice.DeliveryCharge,
    total: invoice.Total,
    paymentMethod: invoice.PaymentMethod,
    transactionId: invoice.TransactionID,
    status: invoice.Status,
    driver: invoice.Driver,
    vehicle: invoice.Vehicle,
    kmRun: invoice.KMRun,
    created: invoice.Created,
    modified: invoice.Modified
  }));
  
  // Apply date filter if provided
  if (date) {
    const filterDate = new Date(date);
    invoices = invoices.filter(invoice => {
      const invoiceDate = new Date(invoice.date);
      return (
        invoiceDate.getFullYear() === filterDate.getFullYear() &&
        invoiceDate.getMonth() === filterDate.getMonth() &&
        invoiceDate.getDate() === filterDate.getDate()
      );
    });
  }
  
  return invoices;
}

/**
 * Get invoice by ID
 * @param {String} invoiceId - The invoice ID
 * @return {Object|null} The invoice object with items, or null if not found
 */
function getInvoiceByIdHtml(invoiceId){
  const data = getInvoiceById(invoiceId);
   if (!data) {
    return null;
  } 
  return JSON.stringify(data);

}

function getInvoiceById(invoiceId) {
  const invoices = getInvoices();
  const invoice = invoices.find(inv => inv.id === invoiceId);
  
  if (!invoice) {
    return null;
  }
  
  // Get invoice items
  const allInvoiceItems = getInvoiceItems();
  const items = allInvoiceItems.filter(item => item.invoiceId === invoiceId);
  
  return {
    ...invoice,
    items: items
  };
}

/**
 * Get all invoice items
 * @return {Array} Array of invoice item objects
 */
function getInvoiceItems() {
  const sheetData = sheetToObjects(CONFIG.SHEETS.INVOICE_ITEMS);
  
  return sheetData.map(item => ({
    id: item.ID,
    invoiceId: item.InvoiceID,
    itemId: item.ItemID,
    name: item.ItemName,
    price: item.Price,
    quantity: item.Quantity,
    discount: item.Discount,
    total: item.Total
  }));
}

/**
 * Filter invoices based on search term and date
 * @param {String} searchTerm - The search term
 * @param {String} date - The date to filter by (YYYY-MM-DD format)
 * @return {Array} Array of filtered invoice objects
 */
function filterInvoicesHtml(searchTerm, date) {
   const data=filterInvoices(searchTerm, date);
  if (!data) {
    return null;
  }
  return JSON.stringify(data);
}
function filterInvoices(searchTerm, date) {
  const invoices = getInvoices(date);

  if (!searchTerm) {
    return invoices;
  }

  const searchTermLower = searchTerm.toLowerCase();

  return invoices.filter(invoice => (
    String(invoice.invoiceNumber || '').toLowerCase().includes(searchTermLower) ||
    String(invoice.customerName || '').toLowerCase().includes(searchTermLower) ||
    String(invoice.customerMobile || '').toLowerCase().includes(searchTermLower) ||
    String(invoice.orderId || '').toLowerCase().includes(searchTermLower) ||
    String(invoice.customerEmail || '').toLowerCase().includes(searchTermLower)
  ));
}

/**
 * Save an invoice (create or update)
 * @param {Object} invoice - The invoice object
 * @return {Object} Response object with success status and message
 */
function saveInvoice(invoice) {
  try {
    // Get settings data
    const settingsSheet = spreadsheet.getSheetByName(CONFIG.SHEETS.SETTINGS);
    const settingsData = settingsSheet.getDataRange().getValues();
    let lastInvoiceNumber = 1000;
    
    // Find lastInvoiceNumber setting
    for (let i = 1; i < settingsData.length; i++) {
      if (settingsData[i][0] === 'LastInvoiceNumber') {
        lastInvoiceNumber = parseInt(settingsData[i][1]);
        break;
      }
    }
    
    // Generate new invoice number
    lastInvoiceNumber++;
    const invoiceNumber = 'INV' + lastInvoiceNumber;
    
    // Create invoice
    const invoicesSheet = spreadsheet.getSheetByName(CONFIG.SHEETS.INVOICES);
    const now = new Date();
    const invoiceId = generateUniqueId();
    
    invoicesSheet.appendRow([
      invoiceId,                // ID
      invoiceNumber,           // InvoiceNumber
      now,                     // Date
      invoice.orderId || '',   // OrderID
      invoice.customerName,    // CustomerName
      invoice.customerMobile,  // CustomerMobile
      invoice.customerEmail,   // CustomerEmail
      invoice.customerAddress, // CustomerAddress
      invoice.customerPin,     // CustomerPIN
      invoice.subtotal,        // Subtotal
      invoice.discount,        // Discount
      invoice.tax,             // Tax
      invoice.deliveryCharge,  // DeliveryCharge
      invoice.total,           // Total
      invoice.paymentMethod,   // PaymentMethod
      invoice.transactionId,   // TransactionID
      invoice.status,          // Status
      invoice.driver,          // Driver
      invoice.vehicle,         // Vehicle
      invoice.kmRun,           // KMRun
      now,                     // Created
      now                      // Modified
    ]);
    
    // Create invoice items
    const invoiceItemsSheet = spreadsheet.getSheetByName(CONFIG.SHEETS.INVOICE_ITEMS);
    
    invoice.items.forEach(item => {
      invoiceItemsSheet.appendRow([
        generateUniqueId(),    // ID
        invoiceId,            // InvoiceID
        item.id,              // ItemID
        item.name,            // ItemName
        item.price,           // Price
        item.quantity,        // Quantity
        item.discount,        // Discount
        item.total            // Total
      ]);
    });
    
    // Update last invoice number in settings
    for (let i = 1; i < settingsData.length; i++) {
      if (settingsData[i][0] === 'LastInvoiceNumber') {
        settingsSheet.getRange(i + 1, 2).setValue(lastInvoiceNumber.toString());
        break;
      }
    }
    
    // Update order status if created from an order
    if (invoice.orderId) {
      changeOrderStatus(invoice.orderId, 'Delivered');
    }
    
    // Send invoice email if email is provided
    if (invoice.customerEmail) {
      sendInvoiceEmail(invoiceNumber, invoice);
    }
    
    return {
      success: true,
      message: 'Invoice created successfully',
      invoiceNumber: invoiceNumber
    };
  } catch (error) {
    Logger.log('Error creating invoice: ' + error.message);
    return {
      success: false,
      message: 'Error creating invoice: ' + error.message
    };
  }
}

/**
 * Delete an invoice
 * @param {String} invoiceId - The ID of the invoice to delete
 * @return {Object} Response object with success status and message
 */
function deleteInvoice(invoiceId) {
  const invoicesSheet = spreadsheet.getSheetByName(CONFIG.SHEETS.INVOICES);
  const data = invoicesSheet.getDataRange().getValues();
  
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === invoiceId) {
      // Found the invoice to delete - mark as cancelled instead of deleting
      const rowIndex = i + 1;
      const statusColumnIndex = getColumnIndexByName(invoicesSheet, 'Status');
      
      if (statusColumnIndex > 0) {
        invoicesSheet.getRange(rowIndex, statusColumnIndex).setValue('Cancelled');
      }
      
      return {
        success: true,
        message: 'Invoice cancelled successfully'
      };
    }
  }
  
  return {
    success: false,
    message: 'Invoice not found'
  };
}

/**
 * Send invoice email
 * @param {String} invoiceNumber - The invoice number
 * @param {Object} invoice - The invoice object
 */
function sendInvoiceEmail(invoiceNumber, invoice) {
  try {
    const restaurantName = getSetting('RestaurantName') || 'FoodExpress';
    const customerEmail = invoice.customerEmail;
    const customerName = invoice.customerName;
    
    // Create email subject
    const subject = `${restaurantName} - Invoice #${invoiceNumber}`;
    
    // Create email body
    let body = `<html><body>`;
    body += `<h2>Invoice #${invoiceNumber}</h2>`;
    body += `<p>Dear ${customerName},</p>`;
    body += `<p>Please find your invoice details below:</p>`;
    
    body += `<h3>Invoice Details:</h3>`;
    body += `<table border="0" cellpadding="5" style="border-collapse: collapse;">`;
    body += `<tr><th align="left">Item</th><th align="center">Quantity</th><th align="right">Price</th></tr>`;
    
    invoice.items.forEach(item => {
      body += `<tr>`;
      body += `<td>${item.name}</td>`;
      body += `<td align="center">${item.quantity}</td>`;
      body += `<td align="right">₹${item.total.toFixed(2)}</td>`;
      body += `</tr>`;
    });
    
    body += `</table>`;
    
    body += `<p><strong>Subtotal:</strong> ₹${invoice.subtotal.toFixed(2)}</p>`;
    if (invoice.discount > 0) {
      body += `<p><strong>Discount:</strong> ₹${invoice.discount.toFixed(2)}</p>`;
    }
    body += `<p><strong>Tax:</strong> ₹${invoice.tax.toFixed(2)}</p>`;
    body += `<p><strong>Delivery Charge:</strong> ₹${invoice.deliveryCharge.toFixed(2)}</p>`;
    body += `<p><strong>Total:</strong> ₹${invoice.total.toFixed(2)}</p>`;
    
    body += `<p><strong>Payment Method:</strong> ${invoice.paymentMethod}</p>`;
    if (invoice.transactionId) {
      body += `<p><strong>Transaction ID:</strong> ${invoice.transactionId}</p>`;
    }
    
    body += `<p>Thank you for your business!</p>`;
    body += `<p>Regards,<br>${restaurantName} Team</p>`;
    body += `</body></html>`;
    
    // Send the email
    MailApp.sendEmail({
      to: customerEmail,
      subject: subject,
      htmlBody: body
    });
  } catch (error) {
    Logger.log('Error sending invoice email: ' + error.message);
  }
}

/* ---------------------- Customer Functions ---------------------- */

/**
 * Get valid PIN codes for delivery
 * @return {Array} Array of valid PIN codes
 */
function getPinCodes() {
  const sheetData = sheetToObjects(CONFIG.SHEETS.PIN_CODES);
  
  // Filter active PIN codes only
  return JSON.stringify(sheetData
    .filter(pin => pin.Status === 'Active')
    .map(pin => pin.PinCode));
}

/**
 * Get doGet handler for web app
 * @param {Object} e - Event object
 * @return {HtmlOutput} HTML output
 */
function doGet(e) {
  // Initialize spreadsheet reference
  spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  CONFIG.SPREADSHEET_ID = spreadsheet.getId();
  let template;
  template = HtmlService.createTemplateFromFile('index');
  // Serve the main HTML file
  return template.evaluate()
    .setTitle('Restaurant Management System')
    .setFaviconUrl('https://www.gstatic.com/images/icons/material/system/1x/restaurant_menu_black_48dp.png')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

