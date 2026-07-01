/****************************************************************
 * Google Apps Script Backend - Version 4.1 (Final & Robust)
 ****************************************************************/

const PROMPTS_SHEET_NAME = "Prompts";
const CATEGORIES_SHEET_NAME = "Categories";
const CONFIG_SHEET_NAME = "Config";
const ADMINS_SHEET_NAME = "Admins";

/**
 * Handles GET requests from the web app.
 * Fetches all necessary data for the initial page load.
 */
function doGet(e) {
  try {
    const prompts = getPrompts();
    const categories = getCategories();
    const admins = getAdmins();
    
    // Return all data in a single object
    return ContentService
      .createTextOutput(JSON.stringify({ prompts, categories, admins }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (error) {
    return ContentService
      .createTextOutput(JSON.stringify({ success: false, message: error.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

/**
 * Handles POST requests from the web app for all create, update, and delete actions.
 */
function doPost(e) {
  try {
    const requestData = JSON.parse(e.postData.contents);
    const { action, data } = requestData;
    switch (action) {
      // Prompt Actions
      case 'addPrompt': return handleAddPrompt(data);
      case 'updatePrompt': return handleUpdatePrompt(data);
      case 'deletePrompt': return handleDeletePrompt(data);
      // Category Actions
      case 'addCategory': return handleAddCategory(data);
      // Admin Actions
      case 'addAdmin': return handleAddAdmin(data);
      case 'updateAdmin': return handleUpdateAdmin(data);
      case 'deleteAdmin': return handleDeleteAdmin(data);
      // Mailbox Actions
      case 'previewShoppingEmails': return handlePreviewShoppingEmails(data);
      case 'deleteShoppingEmails': return handleDeleteShoppingEmails(data);
      default:
        throw new Error("Invalid 'action' specified in POST request.");
    }
  } catch (error) {
    return ContentService
      .createTextOutput(JSON.stringify({ success: false, message: error.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

/**
 * A robust helper function to get a sheet by name and throw a clear error if not found.
 */
function getSheet(sheetName) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
  if (!sheet) {
    throw new Error(`Critical Error: A sheet named "${sheetName}" was not found. Please check spelling and capitalization.`);
  }
  return sheet;
}

// --- Data Fetching Functions ---
function getPrompts() {
  const sheet = getSheet(PROMPTS_SHEET_NAME);
  if (sheet.getLastRow() < 2) return [];
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues();
  return data.map(row => {
    const prompt = {};
    headers.forEach((header, index) => { prompt[header] = row[index]; });
    return prompt;
  });
}

function getCategories() {
  const sheet = getSheet(CATEGORIES_SHEET_NAME);
  if (sheet.getLastRow() < 2) return [];
  return sheet.getRange("A2:A").getValues().flat().filter(String);
}

function getAdmins() {
  const sheet = getSheet(ADMINS_SHEET_NAME);
  if (sheet.getLastRow() < 2) return [];
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues();
  return data.map(row => {
    const admin = {};
    headers.forEach((header, index) => {
      if (header.toLowerCase() !== 'password') { admin[header] = row[index]; }
    });
    return admin;
  });
}

// --- Action Handler Functions ---

function handleAddPrompt(data) {
  const promptsSheet = getSheet(PROMPTS_SHEET_NAME);
  const newId = getNextId();
  const newRow = [newId, data.Title, data.Category, data.Difficulty, data.ImageURL, data.Description, data.PromptText, data.Tags, data.Featured];
  promptsSheet.appendRow(newRow);
  return ContentService.createTextOutput(JSON.stringify({ success: true, newId: newId })).setMimeType(ContentService.MimeType.JSON);
}

function handleUpdatePrompt(data) {
  const promptsSheet = getSheet(PROMPTS_SHEET_NAME);
  const idColumnIndex = 1;
  const idValues = promptsSheet.getRange(idColumnIndex, idColumnIndex, promptsSheet.getLastRow()).getValues();
  for (let i = 0; i < idValues.length; i++) {
    if (idValues[i][0] == data.ID) {
      const rowToUpdate = i + 1;
      const newRowData = [data.ID, data.Title, data.Category, data.Difficulty, data.ImageURL, data.Description, data.PromptText, data.Tags, data.Featured];
      promptsSheet.getRange(rowToUpdate, 1, 1, newRowData.length).setValues([newRowData]);
      return ContentService.createTextOutput(JSON.stringify({ success: true })).setMimeType(ContentService.MimeType.JSON);
    }
  }
  throw new Error("Prompt ID not found for update.");
}

function handleDeletePrompt(data) {
  const promptsSheet = getSheet(PROMPTS_SHEET_NAME);
  const idColumnIndex = 1;
  const idValues = promptsSheet.getRange(1, idColumnIndex, promptsSheet.getLastRow(), 1).getValues();
  for (let i = idValues.length - 1; i >= 1; i--) {
    if (idValues[i][0] == data.ID) {
      promptsSheet.deleteRow(i + 1);
      return ContentService.createTextOutput(JSON.stringify({ success: true })).setMimeType(ContentService.MimeType.JSON);
    }
  }
  throw new Error("Prompt ID not found for deletion.");
}

function handleAddCategory(data) {
  const categorySheet = getSheet(CATEGORIES_SHEET_NAME);
  const newCategory = data.CategoryName.trim();
  if (!newCategory) throw new Error("Category name cannot be empty.");
  const existingCategories = categorySheet.getRange("A2:A").getValues().flat().map(c => c.toLowerCase());
  if (existingCategories.includes(newCategory.toLowerCase())) throw new Error(`Category "${newCategory}" already exists.`);
  categorySheet.appendRow([newCategory]);
  return ContentService.createTextOutput(JSON.stringify({ success: true, category: newCategory })).setMimeType(ContentService.MimeType.JSON);
}

function handleAddAdmin(data) {
  const sheet = getSheet(ADMINS_SHEET_NAME);
  const newId = new Date().getTime();
  const newRow = [newId, data.Username, data.Password, data.Role];
  sheet.appendRow(newRow);
  return ContentService.createTextOutput(JSON.stringify({ success: true })).setMimeType(ContentService.MimeType.JSON);
}

function handleUpdateAdmin(data) {
  const sheet = getSheet(ADMINS_SHEET_NAME);
  const idColumnIndex = 1;
  const idValues = sheet.getRange(1, idColumnIndex, sheet.getLastRow()).getValues();
  for (let i = 1; i < idValues.length; i++) {
    if (idValues[i][0] == data.ID) {
      const rowToUpdate = i + 1;
      const existingPassword = sheet.getRange(rowToUpdate, 3).getValue();
      const newRowData = [data.ID, data.Username, data.Password ? data.Password : existingPassword, data.Role];
      sheet.getRange(rowToUpdate, 1, 1, newRowData.length).setValues([newRowData]);
      return ContentService.createTextOutput(JSON.stringify({ success: true })).setMimeType(ContentService.MimeType.JSON);
    }
  }
  throw new Error("Admin ID not found for update.");
}

function handleDeleteAdmin(data) {
  const sheet = getSheet(ADMINS_SHEET_NAME);
  const idColumnIndex = 1;
  const idValues = sheet.getRange(1, idColumnIndex, sheet.getLastRow()).getValues();
  for (let i = idValues.length - 1; i >= 1; i--) {
    if (idValues[i][0] == data.ID) {
      const adminRole = sheet.getRange(i + 1, 4).getValue();
      if (adminRole === 'Master') throw new Error("Master admin role cannot be deleted.");
      sheet.deleteRow(i + 1);
      return ContentService.createTextOutput(JSON.stringify({ success: true })).setMimeType(ContentService.MimeType.JSON);
    }
  }
  throw new Error("Admin ID not found for deletion.");
}

// --- Mailbox Management Functions ---

function buildShoppingQuery(data) {
  if (data && data.customQuery && data.customQuery.trim()) {
    return data.customQuery.trim();
  }
  return [
    'category:promotions',
    'label:shopping',
    'subject:("order confirmation" OR "order shipped" OR "your order" OR "shipping confirmation" OR "delivery update" OR receipt OR invoice OR "purchase confirmation" OR "payment received")'
  ].join(' OR ');
}

function handlePreviewShoppingEmails(data) {
  const query = buildShoppingQuery(data);
  const threads = GmailApp.search(query, 0, 50);
  const preview = threads.map(function(t) {
    const msg = t.getMessages()[0];
    return {
      subject: t.getFirstMessageSubject(),
      from: msg.getFrom(),
      date: t.getLastMessageDate().toLocaleDateString()
    };
  });
  return ContentService
    .createTextOutput(JSON.stringify({ success: true, count: threads.length, threads: preview, query: query }))
    .setMimeType(ContentService.MimeType.JSON);
}

function handleDeleteShoppingEmails(data) {
  const query = buildShoppingQuery(data);
  var deleted = 0;
  var threads;
  do {
    threads = GmailApp.search(query, 0, 100);
    threads.forEach(function(t) { t.moveToTrash(); deleted++; });
  } while (threads.length === 100);
  return ContentService
    .createTextOutput(JSON.stringify({ success: true, deleted: deleted, query: query }))
    .setMimeType(ContentService.MimeType.JSON);
}

// --- Email Management Prompt Seeder ---
// Run seedEmailPrompts() once from the Apps Script editor to populate
// the prompt library with ready-made email management prompts.

function seedEmailPrompts() {
  const EMAIL_CATEGORY = "Email Management";
  const categorySheet = getSheet(CATEGORIES_SHEET_NAME);
  const existing = categorySheet.getRange("A2:A").getValues().flat().map(c => c.toLowerCase());
  if (!existing.includes(EMAIL_CATEGORY.toLowerCase())) {
    categorySheet.appendRow([EMAIL_CATEGORY]);
  }

  const prompts = [
    {
      Title: "Inbox Triage — Categorise & Prioritise",
      Difficulty: "Beginner",
      ImageURL: "https://images.unsplash.com/photo-1596526131083-e8c633c948d2?w=800",
      Description: "Paste a batch of email subjects/senders and get an instant action plan: reply now, reply later, archive, unsubscribe, or delete.",
      PromptText: `Here is a list of emails from my inbox (format: From | Subject):\n\n[PASTE EMAIL LIST]\n\nFor each email categorise it as one of:\n- URGENT — needs a reply today\n- REPLY LATER — reply within a week\n- READ ONLY — no reply needed, worth keeping\n- ARCHIVE — done, keep for records\n- UNSUBSCRIBE — recurring junk, I should opt out\n- DELETE — safe to trash now\n\nReturn a table with: # | From | Subject | Action | Reason (one line).`,
      Tags: "inbox,triage,prioritise,productivity",
      Featured: false
    },
    {
      Title: "Professional Email Reply Drafter",
      Difficulty: "Beginner",
      ImageURL: "https://images.unsplash.com/photo-1573164713714-d95e436ab8d6?w=800",
      Description: "Give Claude an email you received and your key points, and get a polished, professional reply ready to send.",
      PromptText: `I received this email:\n\n---\n[PASTE ORIGINAL EMAIL]\n---\n\nMy key points to communicate in the reply:\n[BULLET YOUR POINTS]\n\nTone: [formal / friendly / assertive / apologetic]\nLength: [short / medium / detailed]\n\nWrite a complete ready-to-send reply. Include subject line if this is a new thread.`,
      Tags: "reply,draft,professional,writing",
      Featured: true
    },
    {
      Title: "Unsubscribe Request Email",
      Difficulty: "Beginner",
      ImageURL: "https://images.unsplash.com/photo-1611532736597-de2d4265fba3?w=800",
      Description: "Generate a firm but polite unsubscribe or opt-out email when the unsubscribe link doesn't work.",
      PromptText: `Write a short, firm, and polite email requesting to be unsubscribed from a mailing list.\n\nSender/company name: [NAME]\nMy email address: [YOUR EMAIL]\nAny reference (order number, account, etc.): [OPTIONAL]\n\nThe email should:\n- Clearly request removal from all mailing lists\n- Reference my email address so they can find me\n- Be under 80 words\n- Not be aggressive`,
      Tags: "unsubscribe,opt-out,spam,clean inbox",
      Featured: false
    },
    {
      Title: "Gmail / Outlook Filter Rules Generator",
      Difficulty: "Intermediate",
      ImageURL: "https://images.unsplash.com/photo-1484557985045-edf25e08da73?w=800",
      Description: "Describe the emails you want to handle automatically and get exact filter rules for Gmail or Outlook.",
      PromptText: `I want to create automatic email filter rules for [Gmail / Outlook — choose one].\n\nHere are the types of emails I want to auto-manage:\n[DESCRIBE THEM — e.g. "all emails from amazon.com", "anything with 'receipt' in subject", "newsletters I never read"]\n\nFor each rule, tell me:\n1. The exact filter criteria to enter in the settings\n2. The action to apply (label, archive, delete, move to folder, mark read)\n3. Step-by-step where to find that setting in the UI\n\nPrioritise rules that will have the biggest impact on reducing inbox noise.`,
      Tags: "filters,rules,automation,gmail,outlook",
      Featured: true
    },
    {
      Title: "Inbox Zero Weekly Reset Plan",
      Difficulty: "Intermediate",
      ImageURL: "https://images.unsplash.com/photo-1517048676732-d65bc937f952?w=800",
      Description: "Paste your inbox stats and top senders — get a personalised weekly cleanup plan to reach and maintain inbox zero.",
      PromptText: `My current inbox situation:\n- Total emails: [NUMBER]\n- Unread count: [NUMBER]\n- Oldest email date: [DATE]\n- Top senders (copy from email_manager.py stats output):\n[PASTE SENDER LIST]\n\nCreate a personalised inbox zero plan for me:\n1. One-time cleanup steps in priority order (what to delete/unsubscribe first)\n2. A weekly 15-minute maintenance routine\n3. Folder/label structure to organise what I keep\n4. Rules to prevent future overload\n\nBe specific to my sender list above, not generic.`,
      Tags: "inbox zero,organisation,weekly,cleanup,productivity",
      Featured: true
    },
    {
      Title: "Email Thread Summariser",
      Difficulty: "Beginner",
      ImageURL: "https://images.unsplash.com/photo-1552664730-d307ca884978?w=800",
      Description: "Paste a long email chain and get a clear summary with action items extracted.",
      PromptText: `Summarise this email thread concisely:\n\n---\n[PASTE FULL EMAIL THREAD]\n---\n\nProvide:\n1. **One-line summary** — what this thread is about\n2. **Key decisions made** — bullet list\n3. **Action items** — who needs to do what by when\n4. **Open questions** — anything still unresolved\n5. **My required action** — what I specifically need to do next (if anything)\n\nKeep the whole summary under 200 words.`,
      Tags: "summarise,thread,action items,productivity",
      Featured: false
    },
    {
      Title: "Bulk Email Cleanup Strategy",
      Difficulty: "Advanced",
      ImageURL: "https://images.unsplash.com/photo-1454165804606-c3d57bc86b40?w=800",
      Description: "For inboxes with thousands of emails — paste your top senders and volumes, get a strategic deletion and organisation plan.",
      PromptText: `I have [NUMBER] emails in my inbox and need a strategic cleanup plan.\n\nMy top senders by volume (from the email manager stats):\n[PASTE SENDER + COUNT LIST]\n\nMy email providers: [AOL / Outlook / Gmail / ProtonMail / mix]\n\nFor each high-volume sender, recommend:\n- Keep all / Keep recent only (how many days) / Delete all / Unsubscribe\n- Whether to create a filter rule\n- Priority order to tackle them\n\nAlso recommend:\n- A safe "delete everything older than X days" threshold for my situation\n- Folders/labels I should create\n- Time estimate for the full cleanup`,
      Tags: "bulk,cleanup,strategy,6000 emails,large inbox",
      Featured: true
    },
    {
      Title: "Cold Email / Outreach Template",
      Difficulty: "Intermediate",
      ImageURL: "https://images.unsplash.com/photo-1586892478025-2b5472316994?w=800",
      Description: "Write a short, high-response-rate cold email for any outreach purpose.",
      PromptText: `Write a cold outreach email with the following details:\n\nMy name / company: [NAME]\nRecipient role / company: [RECIPIENT]\nPurpose of email: [WHAT YOU WANT — e.g. intro call, partnership, job inquiry]\nOne key value prop or reason they should respond: [YOUR VALUE]\nDesired action (CTA): [e.g. 15-min call, reply with interest]\n\nRequirements:\n- Under 150 words\n- Personalised first line (I will fill in specifics)\n- No buzzwords or hollow compliments\n- One clear CTA at the end\n- Subject line included`,
      Tags: "cold email,outreach,template,sales",
      Featured: false
    },
    {
      Title: "Multi-Mailbox Management Prompt Pack",
      Difficulty: "Advanced",
      ImageURL: "https://images.unsplash.com/photo-1551288049-bebda4e38f71?w=800",
      Description: "A meta-prompt: ask Claude to create a custom set of email management prompts and IMAP search queries tailored to your specific inbox situation.",
      PromptText: `I manage multiple email accounts: [LIST YOUR PROVIDERS — e.g. AOL, Outlook, ProtonMail]\n\nFor each account, here is the main type of content / use case:\n[DESCRIBE EACH — e.g. "AOL — personal + shopping", "Outlook — work", "ProtonMail — private"]\n\nCreate for me:\n1. A set of IMAP search queries I can use in email_manager.py to clean each inbox (format: plain IMAP syntax)\n2. A folder/label structure for each provider\n3. A weekly routine checklist specific to each account\n4. The top 3 filter rules to set up in each provider's settings\n\nTailor everything to my specific mix of accounts and their use cases.`,
      Tags: "multi-mailbox,imap,aol,outlook,protonmail,advanced",
      Featured: true
    }
  ];

  let added = 0;
  prompts.forEach(function(p) {
    const newId = getNextId();
    const row = [newId, p.Title, EMAIL_CATEGORY, p.Difficulty, p.ImageURL, p.Description, p.PromptText, p.Tags, p.Featured];
    getSheet(PROMPTS_SHEET_NAME).appendRow(row);
    added++;
  });

  Logger.log("Email management prompts seeded: " + added + " prompts added to category '" + EMAIL_CATEGORY + "'.");
  return "Done — " + added + " prompts added.";
}

function getNextId() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const configSheet = getSheet(CONFIG_SHEET_NAME);
    const idCounterCell = configSheet.getRange("B2");
    const lastId = idCounterCell.getValue();
    const newId = (typeof lastId === 'number' ? lastId : 0) + 1;
    idCounterCell.setValue(newId);
    return newId;
  } finally {
    lock.releaseLock();
  }
}