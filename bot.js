require("dotenv").config();
const fs = require("fs");
const path = require("path");
const https = require("https");
const { Telegraf, Markup } = require("telegraf");
const { createClient } = require("@supabase/supabase-js");
const XLSX = require("xlsx");

const BOT_TOKEN = process.env.BOT_TOKEN;
const ADMIN_ID = Number(process.env.ADMIN_ID);
const SUPABASE_URL = process.env.SUPABASE_URL;
const SUPABASE_KEY = process.env.SUPABASE_KEY;
const BOT_TITLE = process.env.BOT_TITLE || "PAYPAL SENDING DATA";
const PAYPAL_ACCOUNT_CATEGORY = "PayPal Account";
const PAYPAL_STOCK_TABLE = "stock_paypal";
const LOCAL_ACCOUNT_STORE_PATH = path.join(
  __dirname,
  "paypal_accounts_stock.json",
);

if (!BOT_TOKEN || !ADMIN_ID || !SUPABASE_URL || !SUPABASE_KEY) {
  console.error("Missing required environment variables in .env");
  process.exit(1);
}

const bot = new Telegraf(BOT_TOKEN);
const supabase = createClient(SUPABASE_URL, SUPABASE_KEY, {
  db: { schema: "public" },
});

const userStates = new Map();
const approvalNotifyCooldown = new Map();
let paypalStockTableAvailable = null;

function readLocalAccountStore() {
  try {
    if (!fs.existsSync(LOCAL_ACCOUNT_STORE_PATH)) {
      return { available: [], claimed: [] };
    }
    const raw = fs.readFileSync(LOCAL_ACCOUNT_STORE_PATH, "utf-8");
    const parsed = JSON.parse(raw);
    return {
      available: Array.isArray(parsed.available) ? parsed.available : [],
      claimed: Array.isArray(parsed.claimed) ? parsed.claimed : [],
    };
  } catch (err) {
    console.error("Local account store read error:", err.message);
    return { available: [], claimed: [] };
  }
}

function writeLocalAccountStore(store) {
  fs.writeFileSync(
    LOCAL_ACCOUNT_STORE_PATH,
    JSON.stringify(store, null, 2),
    "utf-8",
  );
}

function escapeHtml(value) {
  return String(value ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function formatPgError(err, fallback = "Database request failed") {
  if (!err) return fallback;
  const parts = [
    err.message,
    err.details,
    err.hint,
    err.code ? `code=${err.code}` : "",
  ].filter(Boolean);
  return parts.length > 0 ? parts.join(" | ") : fallback;
}

function isAdmin(ctx) {
  return ctx.from && Number(ctx.from.id) === ADMIN_ID;
}

function getDhakaDateISO(dateObj = new Date()) {
  return new Intl.DateTimeFormat("en-CA", {
    timeZone: "Asia/Dhaka",
    year: "numeric",
    month: "2-digit",
    day: "2-digit",
  }).format(dateObj);
}

function formatDhakaReadable(dateStrOrObj) {
  const d =
    typeof dateStrOrObj === "string"
      ? new Date(`${dateStrOrObj}T12:00:00+06:00`)
      : dateStrOrObj;
  return new Intl.DateTimeFormat("en-GB", {
    timeZone: "Asia/Dhaka",
    day: "2-digit",
    month: "short",
    year: "numeric",
  })
    .format(d)
    .toLowerCase();
}

function formatDhakaDateTime(dateObj = new Date()) {
  const datePart = formatDhakaReadable(dateObj);
  const timePart = new Intl.DateTimeFormat("en-US", {
    timeZone: "Asia/Dhaka",
    hour: "2-digit",
    minute: "2-digit",
    hour12: true,
  }).format(dateObj);
  return `${datePart}, ${timePart}`;
}

function downloadBufferWithRetry(url, retries = 3) {
  return new Promise((resolve, reject) => {
    const attempt = (remaining) => {
      const req = https.get(url, { family: 4, timeout: 15000 }, (res) => {
        if (
          res.statusCode &&
          res.statusCode >= 300 &&
          res.statusCode < 400 &&
          res.headers.location
        ) {
          return resolve(
            downloadBufferWithRetry(res.headers.location, remaining),
          );
        }
        if (res.statusCode !== 200) {
          res.resume();
          return reject(
            new Error(`Download failed with status ${res.statusCode}`),
          );
        }

        const chunks = [];
        res.on("data", (chunk) => chunks.push(chunk));
        res.on("end", () => resolve(Buffer.concat(chunks)));
      });

      req.on("timeout", () => {
        req.destroy();
        if (remaining > 0) {
          setTimeout(() => attempt(remaining - 1), 800);
        } else {
          reject(new Error("File download timed out"));
        }
      });

      req.on("error", (err) => {
        if (remaining > 0) {
          setTimeout(() => attempt(remaining - 1), 800);
        } else {
          reject(err);
        }
      });
    };

    attempt(retries);
  });
}

function extractEmailsFromLines(lines) {
  const emailRegex = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
  const cleaned = lines
    .map((line) => String(line || "").trim())
    .filter((line) => line.length > 0 && emailRegex.test(line));
  return Array.from(new Set(cleaned));
}

function extractEmailsFromExcelBuffer(buffer) {
  const workbook = XLSX.read(buffer, { type: "buffer" });
  const candidates = [];

  for (const sheetName of workbook.SheetNames) {
    const sheet = workbook.Sheets[sheetName];
    const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: "" });
    for (const row of rows) {
      if (!Array.isArray(row)) continue;
      for (const cell of row) {
        const val = String(cell || "").trim();
        if (val.includes("@")) {
          candidates.push(val);
        }
      }
    }
  }

  return extractEmailsFromLines(candidates);
}

function extractAccountLines(lines) {
  const cleaned = lines
    .map((line) =>
      String(line || "")
        .replace(/\s+/g, " ")
        .trim(),
    )
    .filter((line) => line.length > 0 && line.includes("@"));
  return Array.from(new Set(cleaned));
}

function extractAccountsFromExcelBuffer(buffer) {
  const workbook = XLSX.read(buffer, { type: "buffer" });
  const candidates = [];

  for (const sheetName of workbook.SheetNames) {
    const sheet = workbook.Sheets[sheetName];
    const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: "" });
    for (const row of rows) {
      if (!Array.isArray(row)) continue;
      const cells = row
        .map((c) => String(c || "").trim())
        .filter((c) => c.length > 0);
      if (cells.length === 0) continue;
      if (cells.some((c) => c.includes("@"))) {
        candidates.push(cells.join(" "));
      }
    }
  }

  return extractAccountLines(candidates);
}

async function getAllUnusedMails(subCategoryId) {
  const allRows = [];
  const pageSize = 1000;
  let from = 0;

  while (true) {
    const { data, error } = await supabase
      .from("mail_stock")
      .select("id, email")
      .eq("sub_category_id", subCategoryId)
      .eq("status", "available")
      .is("claimed_by", null)
      .order("id", { ascending: true })
      .range(from, from + pageSize - 1);

    if (error) {
      throw new Error(formatPgError(error, "Failed to load unused mails"));
    }

    if (!data || data.length === 0) break;
    allRows.push(...data);
    if (data.length < pageSize) break;
    from += pageSize;
  }

  return allRows;
}

async function getUnusedMailCount(subCategoryId) {
  const { count, error } = await supabase
    .from("mail_stock")
    .select("*", { count: "exact", head: true })
    .eq("sub_category_id", subCategoryId)
    .eq("status", "available")
    .is("claimed_by", null);

  if (error) {
    throw new Error(formatPgError(error, "Failed to count unused mails"));
  }

  return count || 0;
}

async function getAllUnusedAccounts(categoryName = PAYPAL_ACCOUNT_CATEGORY) {
  if (paypalStockTableAvailable !== false) {
    const allRows = [];
    const pageSize = 1000;
    let from = 0;
    let dbFailed = false;

    while (true) {
      const { data, error } = await supabase
        .from(PAYPAL_STOCK_TABLE)
        .select("id, account_data")
        .eq("category_name", categoryName)
        .eq("status", "available")
        .is("claimed_by", null)
        .order("id", { ascending: true })
        .range(from, from + pageSize - 1);

      if (error) {
        dbFailed = true;
        break;
      }

      if (!data || data.length === 0) break;
      allRows.push(...data);
      if (data.length < pageSize) break;
      from += pageSize;
    }

    if (!dbFailed) {
      paypalStockTableAvailable = true;
      return allRows;
    }
    paypalStockTableAvailable = false;
  }

  const store = readLocalAccountStore();
  return store.available.map((acc, idx) => ({
    id: idx + 1,
    account_data: acc,
  }));
}

async function getUnusedAccountCount(categoryName = PAYPAL_ACCOUNT_CATEGORY) {
  if (paypalStockTableAvailable !== false) {
    const { count, error } = await supabase
      .from(PAYPAL_STOCK_TABLE)
      .select("*", { count: "exact", head: true })
      .eq("category_name", categoryName)
      .eq("status", "available")
      .is("claimed_by", null);

    if (!error) {
      paypalStockTableAvailable = true;
      return count || 0;
    }
    paypalStockTableAvailable = false;
  }

  const store = readLocalAccountStore();
  return store.available.length;
}

async function getUserClaimedAccountCount(userId) {
  if (paypalStockTableAvailable !== false) {
    const { data, error } = await supabase
      .from(PAYPAL_STOCK_TABLE)
      .select("id")
      .eq("claimed_by", userId)
      .eq("status", "claimed");

    if (!error && Array.isArray(data)) {
      paypalStockTableAvailable = true;
      return data.length;
    }
    paypalStockTableAvailable = false;
  }

  const store = readLocalAccountStore();
  return store.claimed.filter(
    (item) => Number(item.claimed_by) === Number(userId),
  ).length;
}

async function saveMailsToSubCategory(
  subCategoryId,
  subCategoryName,
  mails,
  ctx,
) {
  if (!mails || mails.length === 0) {
    return ctx.reply(
      "⚠️ <b>No Valid Emails Found</b>\nPlease provide valid email addresses.",
      {
        parse_mode: "HTML",
      },
    );
  }

  const rows = mails.map((email) => ({
    sub_category_id: subCategoryId,
    email,
    status: "available",
    claimed_by: null,
    claimed_date: null,
    claimed_at: null,
  }));

  const chunkSize = 1000;
  for (let i = 0; i < rows.length; i += chunkSize) {
    const batch = rows.slice(i, i + chunkSize);
    const { error } = await supabase.from("mail_stock").insert(batch);
    if (error) {
      console.error("Stock insert error:", error);
      return ctx.reply(
        `❌ <b>Stock Failed</b>\n<code>${escapeHtml(formatPgError(error, "Unable to insert emails"))}</code>`,
        { parse_mode: "HTML" },
      );
    }
  }

  return ctx.reply(
    `✅ <b>Stock Completed</b>\n• Sub-category: <b>${escapeHtml(subCategoryName)}</b>\n• Added: <code>${mails.length}</code> emails`,
    { parse_mode: "HTML" },
  );
}

async function saveAccountsToCategory(categoryName, accounts, ctx) {
  if (!accounts || accounts.length === 0) {
    return ctx.reply(
      "⚠️ <b>No Valid Accounts Found</b>\nPlease send lines in format: <code>mail@gmail.com pass123 2FAKEY</code>",
      { parse_mode: "HTML" },
    );
  }

  if (paypalStockTableAvailable !== false) {
    const rows = accounts.map((accountData) => ({
      category_name: categoryName,
      account_data: accountData,
      status: "available",
      claimed_by: null,
      claimed_date: null,
      claimed_at: null,
    }));

    let dbFailed = false;
    const chunkSize = 1000;
    for (let i = 0; i < rows.length; i += chunkSize) {
      const batch = rows.slice(i, i + chunkSize);
      const { error } = await supabase.from(PAYPAL_STOCK_TABLE).insert(batch);
      if (error) {
        dbFailed = true;
        break;
      }
    }

    if (!dbFailed) {
      paypalStockTableAvailable = true;
      return ctx.reply(
        `✅ <b>Account Stock Completed</b>\n• Table: <code>${PAYPAL_STOCK_TABLE}</code>\n• Category: <b>${escapeHtml(categoryName)}</b>\n• Added: <code>${accounts.length}</code> accounts`,
        { parse_mode: "HTML" },
      );
    }
    paypalStockTableAvailable = false;
  }

  const store = readLocalAccountStore();
  const existingSet = new Set(store.available);
  let addedCount = 0;
  for (const acc of accounts) {
    if (!existingSet.has(acc)) {
      store.available.push(acc);
      existingSet.add(acc);
      addedCount += 1;
    }
  }
  writeLocalAccountStore(store);

  return ctx.reply(
    `✅ <b>Account Stock Completed</b>\n• Category: <b>${escapeHtml(categoryName)}</b>\n• Added: <code>${addedCount}</code> accounts`,
    { parse_mode: "HTML" },
  );
}

async function getBotActive() {
  const { data, error } = await supabase
    .from("bot_settings")
    .select("is_active")
    .eq("id", 1)
    .single();
  if (error) {
    console.error("getBotActive error:", error.message);
    return true;
  }
  return Boolean(data?.is_active);
}

async function setBotActive(active) {
  const { error } = await supabase
    .from("bot_settings")
    .update({ is_active: active, updated_at: new Date().toISOString() })
    .eq("id", 1);
  if (error) throw error;
}

async function notifyAdminJoinApprovalRequest(userRow, forceSend = false) {
  if (!userRow || Number(userRow.telegram_id) === ADMIN_ID) return;

  const targetId = Number(userRow.telegram_id);
  const now = Date.now();
  const lastSent = approvalNotifyCooldown.get(targetId) || 0;

  if (!forceSend && now - lastSent < 5 * 60 * 1000) {
    return;
  }
  approvalNotifyCooldown.set(targetId, now);

  const usernameHtml = userRow.username
    ? `<code>@${escapeHtml(userRow.username)}</code>`
    : "<code>N/A</code>";

  const msg = [
    `🔐 <b>NEW ACCESS REQUEST</b>`,
    `────────────────────`,
    `• <b>Name:</b> ${escapeHtml(userRow.first_name || "User")}`,
    `• <b>Username:</b> ${usernameHtml}`,
    `• <b>User ID:</b> <code>${targetId}</code>`,
    `• <b>Time:</b> <code>${escapeHtml(formatDhakaDateTime(new Date()))}</code>`,
    ``,
    `Approve this user to allow bot access:`,
  ].join("\n");

  try {
    await bot.telegram.sendMessage(ADMIN_ID, msg, {
      parse_mode: "HTML",
      ...Markup.inlineKeyboard([
        [
          Markup.button.callback("✅ Approve", `adm_approve_user:${targetId}`),
          Markup.button.callback("❌ Reject", `adm_reject_user:${targetId}`),
        ],
      ]),
    });
  } catch (err) {
    console.error("❌ Admin access request notify failed:", err);
  }
}

async function notifyAdminMailClaimed(
  ctx,
  subCategoryId,
  subCategoryName,
  claimedCount,
) {
  const from = ctx.from;
  if (!from) return;

  const remainingStock = await getUnusedMailCount(subCategoryId);
  const usernameHtml = from.username
    ? `<code>@${escapeHtml(from.username)}</code>`
    : "<code>N/A</code>";

  const msg = [
    `📤 <b>MAIL CLAIMED</b>`,
    `────────────────────`,
    `• <b>User:</b> ${escapeHtml(from.first_name || "User")} (${usernameHtml})`,
    `• <b>User ID:</b> <code>${from.id}</code>`,
    `• <b>Sub-category:</b> <b>${escapeHtml(subCategoryName)}</b>`,
    `• <b>Taken Mails:</b> <code>${claimedCount}</code> pcs`,
    `• <b>Remaining Stock:</b> <code>${remainingStock}</code> pcs`,
    `• <b>Time:</b> <code>${escapeHtml(formatDhakaDateTime(new Date()))}</code>`,
  ].join("\n");

  try {
    await bot.telegram.sendMessage(ADMIN_ID, msg, { parse_mode: "HTML" });
  } catch (err) {
    console.error("❌ Admin mail claim notify failed:", err);
  }
}

async function notifyAdminAccountClaimed(ctx, categoryName, claimedCount) {
  const from = ctx.from;
  if (!from) return;

  const remainingStock = await getUnusedAccountCount(categoryName);
  const usernameHtml = from.username
    ? `<code>@${escapeHtml(from.username)}</code>`
    : "<code>N/A</code>";

  const msg = [
    `🔐 <b>ACCOUNT CLAIMED</b>`,
    `────────────────────`,
    `• <b>User:</b> ${escapeHtml(from.first_name || "User")} (${usernameHtml})`,
    `• <b>User ID:</b> <code>${from.id}</code>`,
    `• <b>Category:</b> <b>${escapeHtml(categoryName)}</b>`,
    `• <b>Taken Accounts:</b> <code>${claimedCount}</code> pcs`,
    `• <b>Remaining Stock:</b> <code>${remainingStock}</code> pcs`,
    `• <b>Time:</b> <code>${escapeHtml(formatDhakaDateTime(new Date()))}</code>`,
  ].join("\n");

  try {
    await bot.telegram.sendMessage(ADMIN_ID, msg, { parse_mode: "HTML" });
  } catch (err) {
    console.error("❌ Admin account claim notify failed:", err);
  }
}

async function ensureUser(ctx) {
  const from = ctx.from;
  if (!from) return null;

  const isSuperAdmin = Number(from.id) === ADMIN_ID;

  const { data: existing, error: selectError } = await supabase
    .from("users")
    .select("*")
    .eq("telegram_id", from.id)
    .maybeSingle();

  if (selectError) {
    throw new Error(`Select user failed: ${selectError.message}`);
  }

  if (!existing) {
    const { data: created, error: insertError } = await supabase
      .from("users")
      .insert({
        telegram_id: from.id,
        username: from.username || null,
        first_name: from.first_name || "User",
        is_blocked: false,
        is_approved: isSuperAdmin,
        withdrawn_mail_count: 0,
      })
      .select("*")
      .single();

    if (insertError) {
      throw new Error(`Insert user failed: ${insertError.message}`);
    }
    if (!isSuperAdmin) {
      notifyAdminJoinApprovalRequest(created, true).catch(() => {});
    }
    return created;
  }

  const nextUsername = from.username ?? existing.username ?? null;
  const nextFirstName = from.first_name ?? existing.first_name ?? "User";

  const { data: updated, error: updateError } = await supabase
    .from("users")
    .update({
      username: nextUsername,
      first_name: nextFirstName,
    })
    .eq("telegram_id", from.id)
    .select("*")
    .single();

  if (updateError) {
    console.error("Update user warning:", updateError.message);
    return { ...existing, username: nextUsername, first_name: nextFirstName };
  }

  return updated;
}

function userMainKeyboard(userId) {
  const rows = [["📥 Get Mail", "🔐 Get Account"], ["👤 Profile"]];
  if (Number(userId) === ADMIN_ID) {
    rows.push(["🛠️ Admin Panel"]);
  }
  return Markup.keyboard(rows).resize();
}

function subCategorySelectionKeyboard() {
  return Markup.keyboard([["⬅️ Main Menu"]]).resize();
}

function mailOptionKeyboard() {
  return Markup.keyboard([
    ["Get One Piece"],
    ["Get Bulk"],
    ["Back", "⬅️ Main Menu"],
  ]).resize();
}

function accountOptionKeyboard() {
  return Markup.keyboard([
    ["Get One Account"],
    ["Get Bulk Account"],
    ["⬅️ Main Menu"],
  ]).resize();
}

async function adminPanelKeyboard() {
  const active = await getBotActive();
  return Markup.keyboard([
    ["📦 Stock Mail", "🗑️ Remove Mail"],
    ["➕ Stock Account", "🧹 Remove Account"],
    ["🗂️ Manage Categories", "👥 Users List"],
    ["⏳ Pending Requests", "🚫 Block / Unblock"],
    [
      active ? "🔴 Bot: ON (Turn OFF)" : "🟢 Bot: OFF (Turn ON)",
      "⬅️ Back to User Menu",
    ],
  ]).resize();
}

async function showAdminPanel(ctx) {
  userStates.delete(ctx.from.id);
  const kb = await adminPanelKeyboard();
  return ctx.reply(
    [
      `🛠️ <b>${escapeHtml(BOT_TITLE)} — ADMIN PANEL</b>`,
      `────────────────────`,
      `• <b>Inventory:</b> Stock & remove mails / PayPal accounts`,
      `• <b>Access Control:</b> Approve, block & manage users`,
    ].join("\n"),
    {
      parse_mode: "HTML",
      ...kb,
    },
  );
}

async function showSubCategoriesForCategory(ctx, catId, editExisting = false) {
  const { data: cat } = await supabase
    .from("categories")
    .select("id, name")
    .eq("id", catId)
    .maybeSingle();

  const { data: subCats, error } = await supabase
    .from("sub_categories")
    .select("id, name")
    .eq("category_id", catId)
    .order("name", { ascending: true });

  if (error) {
    return ctx.reply("❌ Failed to load sub-categories.", {
      parse_mode: "HTML",
    });
  }
  if (!subCats || subCats.length === 0) {
    const emptyText = "📭 <b>No Sub-categories Found</b> in this category.";
    if (editExisting) {
      return ctx.editMessageText(emptyText, { parse_mode: "HTML" });
    }
    return ctx.reply(emptyText, {
      parse_mode: "HTML",
      ...subCategorySelectionKeyboard(),
    });
  }

  const buttons = [];
  for (const sc of subCats) {
    const unusedCount = await getUnusedMailCount(sc.id);
    buttons.push([
      Markup.button.callback(
        `📄 ${sc.name}  •  Stock: ${unusedCount}`,
        `get_subcat:${sc.id}`,
      ),
    ]);
  }

  const title = `📂 <b>${escapeHtml(cat?.name || "Sub-categories")}</b>\nSelect a Sub-category:`;
  if (editExisting) {
    return ctx.editMessageText(title, {
      parse_mode: "HTML",
      ...Markup.inlineKeyboard(buttons),
    });
  }

  await ctx.reply("👇 Choose from the sub-categories below:", {
    parse_mode: "HTML",
    ...subCategorySelectionKeyboard(),
  });

  return ctx.reply(title, {
    parse_mode: "HTML",
    ...Markup.inlineKeyboard(buttons),
  });
}

async function openSubCategoryDetailCard(ctx, subCatId, editInline = false) {
  const { data: subCat } = await supabase
    .from("sub_categories")
    .select("id, name, category_id")
    .eq("id", subCatId)
    .single();

  if (!subCat) {
    return ctx.reply("❌ Sub-category not found.", { parse_mode: "HTML" });
  }

  const available = await getUnusedMailCount(subCatId);

  userStates.set(ctx.from.id, {
    step: "subcat_options",
    categoryId: subCat.category_id,
    subCategoryId: subCat.id,
    subCategoryName: subCat.name,
    available,
  });

  const cardText = [
    `✉️ <b>${escapeHtml(subCat.name.toUpperCase())}</b>`,
    `────────────────────`,
    `• <b>Product:</b> ${escapeHtml(subCat.name)}`,
    `• <b>Available Stock:</b> <code>${available}</code> pcs`,
    `• <b>Mode:</b> Single or Bulk Claim`,
  ].join("\n");

  if (editInline && ctx.callbackQuery) {
    await ctx.editMessageText(cardText, { parse_mode: "HTML" }).catch(() => {});
  } else {
    await ctx.reply(cardText, { parse_mode: "HTML" });
  }

  return ctx.reply("Select an option below:", {
    parse_mode: "HTML",
    ...mailOptionKeyboard(),
  });
}

async function openPayPalAccountCard(ctx, editInline = false) {
  const available = await getUnusedAccountCount(PAYPAL_ACCOUNT_CATEGORY);

  userStates.set(ctx.from.id, {
    step: "account_options",
    accountCategory: PAYPAL_ACCOUNT_CATEGORY,
    available,
  });

  const cardText = [
    `🔐 <b>${escapeHtml(PAYPAL_ACCOUNT_CATEGORY.toUpperCase())}</b>`,
    `────────────────────`,
    `• <b>Product:</b> ${escapeHtml(PAYPAL_ACCOUNT_CATEGORY)} (Mail Pass 2FA)`,
    `• <b>Available Stock:</b> <code>${available}</code> pcs`,
    `• <b>Mode:</b> Single or Bulk Claim`,
  ].join("\n");

  if (editInline && ctx.callbackQuery) {
    await ctx.editMessageText(cardText, { parse_mode: "HTML" }).catch(() => {});
  } else {
    await ctx.reply(cardText, { parse_mode: "HTML" });
  }

  return ctx.reply("Select an option below:", {
    parse_mode: "HTML",
    ...accountOptionKeyboard(),
  });
}

async function claimMailsAndDeliver(ctx, subCategoryId, subCategoryName, qty) {
  const userId = ctx.from.id;
  const currentAvailable = await getUnusedMailCount(subCategoryId);

  if (!currentAvailable || currentAvailable <= 0) {
    return ctx.reply(
      "⚠️ Sorry, no unused emails remain in this sub-category.",
      {
        parse_mode: "HTML",
      },
    );
  }

  if (qty > currentAvailable) {
    return ctx.reply(
      `⚠️ Only <code>${currentAvailable}</code> unused emails available. Enter <code>${currentAvailable}</code> or less.`,
      { parse_mode: "HTML" },
    );
  }

  const dhakaDate = getDhakaDateISO();
  const { data: claimedMails, error } = await supabase.rpc(
    "claim_mails_atomic",
    {
      p_user_id: userId,
      p_sub_category_id: subCategoryId,
      p_quantity: qty,
      p_claimed_date: dhakaDate,
    },
  );

  if (error || !claimedMails || claimedMails.length === 0) {
    return ctx.reply("❌ Failed to process email claim. Please try again.", {
      parse_mode: "HTML",
    });
  }

  notifyAdminMailClaimed(
    ctx,
    subCategoryId,
    subCategoryName,
    claimedMails.length,
  ).catch(() => {});

  if (claimedMails.length === 1) {
    const singleEmail = claimedMails[0].email;
    return ctx.reply(
      [
        `✅ <b>ONE PIECE CLAIMED</b>`,
        `────────────────────`,
        `• <b>Sub-category:</b> <b>${escapeHtml(subCategoryName)}</b>`,
        `• <b>Email:</b> <code>${escapeHtml(singleEmail)}</code>`,
        `• <b>Date:</b> <code>${escapeHtml(formatDhakaReadable(dhakaDate))}</code>`,
      ].join("\n"),
      { parse_mode: "HTML" },
    );
  }

  const content = claimedMails.map((m) => m.email).join("\n");
  const safeSub = subCategoryName.replace(/[^a-zA-Z0-9_-]/g, "_");
  const filename = `${safeSub}_${dhakaDate}_${claimedMails.length}.txt`;

  return ctx.replyWithDocument(
    { source: Buffer.from(content, "utf-8"), filename },
    {
      caption: `✅ Delivered <code>${claimedMails.length}</code> emails on <code>${escapeHtml(formatDhakaReadable(dhakaDate))}</code>.`,
      parse_mode: "HTML",
    },
  );
}

async function claimAccountsAndDeliver(ctx, categoryName, qty) {
  const userId = ctx.from.id;
  const currentAvailable = await getUnusedAccountCount(categoryName);

  if (!currentAvailable || currentAvailable <= 0) {
    return ctx.reply("⚠️ Sorry, no unused PayPal accounts remain in stock.", {
      parse_mode: "HTML",
    });
  }

  if (qty > currentAvailable) {
    return ctx.reply(
      `⚠️ Only <code>${currentAvailable}</code> unused accounts available. Enter <code>${currentAvailable}</code> or less.`,
      { parse_mode: "HTML" },
    );
  }

  const dhakaDate = getDhakaDateISO();
  let claimedAccounts = [];

  if (paypalStockTableAvailable !== false) {
    const { data, error } = await supabase.rpc("claim_stock_paypal_atomic", {
      p_user_id: userId,
      p_category_name: categoryName,
      p_quantity: qty,
      p_claimed_date: dhakaDate,
    });

    if (!error && Array.isArray(data) && data.length > 0) {
      paypalStockTableAvailable = true;
      claimedAccounts = data;
    } else if (error) {
      const { data: rowsToClaim, error: selErr } = await supabase
        .from(PAYPAL_STOCK_TABLE)
        .select("id, account_data")
        .eq("category_name", categoryName)
        .eq("status", "available")
        .is("claimed_by", null)
        .order("id", { ascending: true })
        .limit(qty);

      if (!selErr && rowsToClaim && rowsToClaim.length > 0) {
        const ids = rowsToClaim.map((r) => r.id);
        const { error: updErr } = await supabase
          .from(PAYPAL_STOCK_TABLE)
          .update({
            status: "claimed",
            claimed_by: userId,
            claimed_date: dhakaDate,
            claimed_at: new Date().toISOString(),
          })
          .in("id", ids);

        if (!updErr) {
          paypalStockTableAvailable = true;
          claimedAccounts = rowsToClaim;
        } else {
          paypalStockTableAvailable = false;
        }
      } else if (selErr) {
        paypalStockTableAvailable = false;
      }
    }
  }

  if (claimedAccounts.length === 0) {
    const store = readLocalAccountStore();
    const picked = store.available.splice(0, qty);
    for (const acc of picked) {
      store.claimed.push({
        account_data: acc,
        claimed_by: userId,
        claimed_date: dhakaDate,
        claimed_at: new Date().toISOString(),
      });
    }
    writeLocalAccountStore(store);
    claimedAccounts = picked.map((account_data, idx) => ({
      id: idx + 1,
      account_data,
    }));
  }

  if (!claimedAccounts || claimedAccounts.length === 0) {
    return ctx.reply("❌ Failed to process account claim. Please try again.", {
      parse_mode: "HTML",
    });
  }

  notifyAdminAccountClaimed(ctx, categoryName, claimedAccounts.length).catch(
    () => {},
  );

  if (claimedAccounts.length === 1) {
    const singleAccount = claimedAccounts[0].account_data;
    return ctx.reply(
      [
        `✅ <b>PAYPAL ACCOUNT CLAIMED</b>`,
        `────────────────────`,
        `• <b>Category:</b> <b>${escapeHtml(categoryName)}</b>`,
        `• <b>Credentials (Mail Pass 2FA):</b>`,
        `<code>${escapeHtml(singleAccount)}</code>`,
        `• <b>Date:</b> <code>${escapeHtml(formatDhakaReadable(dhakaDate))}</code>`,
      ].join("\n"),
      { parse_mode: "HTML" },
    );
  }

  const content = claimedAccounts.map((a) => a.account_data).join("\n");
  const filename = `PayPal_Accounts_${dhakaDate}_${claimedAccounts.length}.txt`;

  return ctx.replyWithDocument(
    { source: Buffer.from(content, "utf-8"), filename },
    {
      caption: `✅ Delivered <code>${claimedAccounts.length}</code> PayPal accounts on <code>${escapeHtml(formatDhakaReadable(dhakaDate))}</code>.`,
      parse_mode: "HTML",
    },
  );
}

async function sendHomeMenu(ctx) {
  userStates.delete(ctx.from.id);
  return ctx.reply(
    [
      `✨ <b>${escapeHtml(BOT_TITLE)}</b>`,
      `────────────────────`,
      `• <b>Get Mail:</b> Claim single or bulk emails`,
      `• <b>Get Account:</b> Claim PayPal accounts (Mail Pass 2FA)`,
      `• <b>Profile:</b> View claimed history & stats`,
    ].join("\n"),
    {
      parse_mode: "HTML",
      ...userMainKeyboard(ctx.from.id),
    },
  );
}

bot.catch((err, ctx) => {
  console.error("❌ BOT ERROR:", err);
  if (ctx && ctx.reply) {
    const detail = err?.message
      ? `\n<code>${escapeHtml(err.message)}</code>`
      : "";
    ctx
      .reply(
        `⚠️ <b>Unexpected Error</b>\nSomething went wrong. Please check the server logs.${detail}`,
        {
          parse_mode: "HTML",
        },
      )
      .catch(() => {});
  }
});

// ==================== ACCESS CONTROL MIDDLEWARE ====================
bot.use(async (ctx, next) => {
  if (!ctx.from) return next();

  try {
    const user = await ensureUser(ctx);

    if (user && user.is_blocked && !isAdmin(ctx)) {
      if (ctx.callbackQuery) {
        await ctx
          .answerCbQuery("Access Denied", { show_alert: true })
          .catch(() => {});
      }
      return ctx.reply(
        "⛔ <b>Access Denied</b>\nYour account has been suspended. Please contact admin.",
        { parse_mode: "HTML", ...Markup.removeKeyboard() },
      );
    }

    if (!isAdmin(ctx) && (!user || !user.is_approved)) {
      notifyAdminJoinApprovalRequest(user, false).catch(() => {});
      if (ctx.callbackQuery) {
        await ctx
          .answerCbQuery("Approval required from Admin", { show_alert: true })
          .catch(() => {});
      }
      return ctx.reply(
        [
          `🔒 <b>PERMISSION REQUIRED</b>`,
          `────────────────────`,
          `আপনার এই বট ব্যবহার করার অনুমতি নেই।`,
          `অ্যাডমিনের কাছে আপনার রিকোয়েস্ট পাঠানো হয়েছে। অ্যাডমিন অ্যাপ্রুভ করলে আপনি বটটি ব্যবহার করতে পারবেন।`,
          ``,
          `• <b>Your User ID:</b> <code>${ctx.from.id}</code>`,
        ].join("\n"),
        { parse_mode: "HTML", ...Markup.removeKeyboard() },
      );
    }

    const botActive = await getBotActive();
    if (!botActive && !isAdmin(ctx)) {
      return ctx.reply(
        "⏸️ <b>Maintenance Mode</b>\nThe bot is currently turned <b>OFF</b>. Please try again later.",
        { parse_mode: "HTML" },
      );
    }
  } catch (err) {
    console.error("❌ Middleware DB Error:", err.message || err);
    return ctx.reply(
      "❌ <b>Database Connection Error</b>\nPlease verify your Supabase schema and <code>.env</code> configuration.",
      { parse_mode: "HTML" },
    );
  }

  return next();
});

// ==================== ADMIN APPROVAL ACTIONS ====================

bot.action(/^adm_approve_user:(\d+)$/, async (ctx) => {
  if (!isAdmin(ctx)) return;
  const targetId = Number(ctx.match[1]);

  const { data: updatedUser, error } = await supabase
    .from("users")
    .update({ is_approved: true, is_blocked: false })
    .eq("telegram_id", targetId)
    .select("*")
    .single();

  if (error || !updatedUser) {
    await ctx.answerCbQuery("Failed to approve user", { show_alert: true });
    return;
  }

  approvalNotifyCooldown.delete(targetId);
  await ctx.answerCbQuery("User Approved!");

  const usernameHtml = updatedUser.username
    ? `<code>@${escapeHtml(updatedUser.username)}</code>`
    : "<code>N/A</code>";

  await ctx
    .editMessageText(
      [
        `✅ <b>USER APPROVED</b>`,
        `────────────────────`,
        `• <b>Name:</b> ${escapeHtml(updatedUser.first_name || "User")}`,
        `• <b>Username:</b> ${usernameHtml}`,
        `• <b>User ID:</b> <code>${targetId}</code>`,
        `• <b>Status:</b> 🟢 <b>APPROVED</b>`,
      ].join("\n"),
      { parse_mode: "HTML" },
    )
    .catch(() => {});

  bot.telegram
    .sendMessage(
      targetId,
      [
        `✅ <b>ACCESS APPROVED</b>`,
        `────────────────────`,
        `অ্যাডমিন আপনার রিকোয়েস্ট অ্যাপ্রুভ করেছেন। এখন আপনি বটটি ব্যবহার করতে পারবেন।`,
      ].join("\n"),
      {
        parse_mode: "HTML",
        ...userMainKeyboard(targetId),
      },
    )
    .catch((e) => console.error("User approval notify failed:", e));
});

bot.action(/^adm_reject_user:(\d+)$/, async (ctx) => {
  if (!isAdmin(ctx)) return;
  const targetId = Number(ctx.match[1]);

  const { data: updatedUser, error } = await supabase
    .from("users")
    .update({ is_approved: false, is_blocked: true })
    .eq("telegram_id", targetId)
    .select("*")
    .single();

  if (error || !updatedUser) {
    await ctx.answerCbQuery("Failed to reject user", { show_alert: true });
    return;
  }

  await ctx.answerCbQuery("User Rejected & Blocked");

  const usernameHtml = updatedUser.username
    ? `<code>@${escapeHtml(updatedUser.username)}</code>`
    : "<code>N/A</code>";

  await ctx
    .editMessageText(
      [
        `❌ <b>ACCESS REJECTED</b>`,
        `────────────────────`,
        `• <b>Name:</b> ${escapeHtml(updatedUser.first_name || "User")}`,
        `• <b>Username:</b> ${usernameHtml}`,
        `• <b>User ID:</b> <code>${targetId}</code>`,
        `• <b>Status:</b> 🚫 <b>REJECTED / BLOCKED</b>`,
      ].join("\n"),
      { parse_mode: "HTML" },
    )
    .catch(() => {});

  bot.telegram
    .sendMessage(
      targetId,
      `❌ <b>ACCESS REJECTED</b>\nঅ্যাডমিন আপনার অ্যাক্সেস রিকোয়েস্ট বাতিল করেছেন।`,
      { parse_mode: "HTML", ...Markup.removeKeyboard() },
    )
    .catch(() => {});
});

bot.hears("⏳ Pending Requests", async (ctx) => {
  if (!isAdmin(ctx)) return;

  const { data: pendingUsers, error } = await supabase
    .from("users")
    .select("telegram_id, first_name, username, created_at")
    .eq("is_approved", false)
    .eq("is_blocked", false)
    .order("created_at", { ascending: false })
    .limit(30);

  if (error) {
    return ctx.reply("❌ Failed to load pending requests.", {
      parse_mode: "HTML",
    });
  }

  if (!pendingUsers || pendingUsers.length === 0) {
    return ctx.reply("📭 <b>No Pending Approval Requests</b>", {
      parse_mode: "HTML",
    });
  }

  await ctx.reply(`⏳ <b>PENDING REQUESTS (${pendingUsers.length})</b>`, {
    parse_mode: "HTML",
  });

  for (const u of pendingUsers) {
    const usernameHtml = u.username
      ? `<code>@${escapeHtml(u.username)}</code>`
      : "<code>N/A</code>";
    await ctx.reply(
      [
        `👤 <b>${escapeHtml(u.first_name || "User")}</b> (${usernameHtml})`,
        `• <b>User ID:</b> <code>${u.telegram_id}</code>`,
      ].join("\n"),
      {
        parse_mode: "HTML",
        ...Markup.inlineKeyboard([
          [
            Markup.button.callback(
              "✅ Approve",
              `adm_approve_user:${u.telegram_id}`,
            ),
            Markup.button.callback(
              "❌ Reject",
              `adm_reject_user:${u.telegram_id}`,
            ),
          ],
        ]),
      },
    );
  }
});

// ==================== NAVIGATION ====================

bot.start((ctx) => sendHomeMenu(ctx));

bot.hears("⬅️ Main Menu", (ctx) => sendHomeMenu(ctx));

bot.hears("Back", async (ctx) => {
  const state = userStates.get(ctx.from.id);
  if (state && state.categoryId) {
    userStates.delete(ctx.from.id);
    return showSubCategoriesForCategory(ctx, state.categoryId, false);
  }
  return sendHomeMenu(ctx);
});

bot.hears("🛠️ Admin Panel", async (ctx) => {
  if (!isAdmin(ctx)) return;
  return showAdminPanel(ctx);
});

bot.hears("⬅️ Back to Admin Panel", async (ctx) => {
  if (!isAdmin(ctx)) return;
  return showAdminPanel(ctx);
});

bot.hears("❌ Cancel", async (ctx) => {
  if (!isAdmin(ctx)) return;
  return showAdminPanel(ctx);
});

bot.hears("⬅️ Back to User Menu", async (ctx) => {
  userStates.delete(ctx.from.id);
  return ctx.reply("📋 <b>Main Menu</b>", {
    parse_mode: "HTML",
    ...userMainKeyboard(ctx.from.id),
  });
});

// ==================== USER FLOWS (GET MAIL & GET ACCOUNT) ====================

bot.hears("📥 Get Mail", async (ctx) => {
  const { data: categories, error } = await supabase
    .from("categories")
    .select("id, name")
    .order("name", { ascending: true });

  if (error) {
    return ctx.reply("❌ Failed to load categories.", { parse_mode: "HTML" });
  }
  if (!categories || categories.length === 0) {
    return ctx.reply("📭 <b>No Categories Available</b>", {
      parse_mode: "HTML",
    });
  }

  const buttons = categories.map((cat) => [
    Markup.button.callback(`📁 ${cat.name}`, `get_cat:${cat.id}`),
  ]);

  return ctx.reply("🗂️ <b>Select a Category</b>", {
    parse_mode: "HTML",
    ...Markup.inlineKeyboard(buttons),
  });
});

bot.action(/^get_cat:(\d+)$/, async (ctx) => {
  await ctx.answerCbQuery();
  const catId = Number(ctx.match[1]);
  return showSubCategoriesForCategory(ctx, catId, true);
});

bot.action(/^get_subcat:(\d+)$/, async (ctx) => {
  await ctx.answerCbQuery();
  const subCatId = Number(ctx.match[1]);
  return openSubCategoryDetailCard(ctx, subCatId, true);
});

bot.hears("Get One Piece", async (ctx) => {
  const state = userStates.get(ctx.from.id);
  if (!state || !state.subCategoryId) {
    return ctx.reply(
      "⚠️ Please select a Sub-category first from <b>Get Mail</b>.",
      {
        parse_mode: "HTML",
      },
    );
  }

  const updatedAvailable = await getUnusedMailCount(state.subCategoryId);
  userStates.set(ctx.from.id, {
    ...state,
    step: "subcat_options",
    available: updatedAvailable,
  });

  if (updatedAvailable <= 0) {
    return ctx.reply(
      `⚠️ <b>Out of Stock</b>\nNo unused emails available in <b>${escapeHtml(state.subCategoryName)}</b>.`,
      { parse_mode: "HTML" },
    );
  }

  await claimMailsAndDeliver(
    ctx,
    state.subCategoryId,
    state.subCategoryName,
    1,
  );

  const remaining = await getUnusedMailCount(state.subCategoryId);
  userStates.set(ctx.from.id, {
    ...state,
    step: "subcat_options",
    available: remaining,
  });
});

bot.hears("Get Bulk", async (ctx) => {
  const state = userStates.get(ctx.from.id);
  if (!state || !state.subCategoryId) {
    return ctx.reply(
      "⚠️ Please select a Sub-category first from <b>Get Mail</b>.",
      {
        parse_mode: "HTML",
      },
    );
  }

  const available = await getUnusedMailCount(state.subCategoryId);
  if (available <= 0) {
    return ctx.reply(
      `⚠️ <b>Out of Stock</b>\nNo unused emails available in <b>${escapeHtml(state.subCategoryName)}</b>.`,
      { parse_mode: "HTML" },
    );
  }

  userStates.set(ctx.from.id, {
    ...state,
    step: "awaiting_claim_qty",
    available,
  });

  return ctx.reply(
    [
      `📦 <b>BULK CLAIM — ${escapeHtml(state.subCategoryName)}</b>`,
      `────────────────────`,
      `• <b>Available Stock:</b> <code>${available}</code> pcs`,
      `• <b>Enter Quantity:</b> <code>1</code> – <code>${available}</code>`,
    ].join("\n"),
    { parse_mode: "HTML" },
  );
});

// ==================== GET ACCOUNT FLOW (PAYPAL ACCOUNT) ====================

bot.hears("🔐 Get Account", async (ctx) => {
  try {
    const available = await getUnusedAccountCount(PAYPAL_ACCOUNT_CATEGORY);

    return ctx.reply("🗂️ <b>Select Account Category</b>", {
      parse_mode: "HTML",
      ...Markup.inlineKeyboard([
        [
          Markup.button.callback(
            `💳 ${PAYPAL_ACCOUNT_CATEGORY}  •  Stock: ${available}`,
            "get_acc_paypal",
          ),
        ],
      ]),
    });
  } catch (err) {
    console.error("❌ Get Account error:", err);
    return ctx.reply(
      `❌ <b>Error</b>\n<code>${escapeHtml(err.message || "Unknown error")}</code>`,
      { parse_mode: "HTML" },
    );
  }
});

bot.action("get_acc_paypal", async (ctx) => {
  await ctx.answerCbQuery();
  return openPayPalAccountCard(ctx, true);
});

bot.hears("Get One Account", async (ctx) => {
  const state = userStates.get(ctx.from.id);
  if (!state || !state.accountCategory) {
    return ctx.reply(
      "⚠️ Please select <b>PayPal Account</b> first from <b>Get Account</b>.",
      {
        parse_mode: "HTML",
      },
    );
  }

  const updatedAvailable = await getUnusedAccountCount(PAYPAL_ACCOUNT_CATEGORY);
  userStates.set(ctx.from.id, {
    ...state,
    step: "account_options",
    available: updatedAvailable,
  });

  if (updatedAvailable <= 0) {
    return ctx.reply(
      `⚠️ <b>Out of Stock</b>\nNo unused <b>${escapeHtml(PAYPAL_ACCOUNT_CATEGORY)}</b> available right now.`,
      { parse_mode: "HTML" },
    );
  }

  await claimAccountsAndDeliver(ctx, PAYPAL_ACCOUNT_CATEGORY, 1);

  const remaining = await getUnusedAccountCount(PAYPAL_ACCOUNT_CATEGORY);
  userStates.set(ctx.from.id, {
    ...state,
    step: "account_options",
    available: remaining,
  });
});

bot.hears("Get Bulk Account", async (ctx) => {
  const state = userStates.get(ctx.from.id);
  if (!state || !state.accountCategory) {
    return ctx.reply(
      "⚠️ Please select <b>PayPal Account</b> first from <b>Get Account</b>.",
      {
        parse_mode: "HTML",
      },
    );
  }

  const available = await getUnusedAccountCount(PAYPAL_ACCOUNT_CATEGORY);
  if (available <= 0) {
    return ctx.reply(
      `⚠️ <b>Out of Stock</b>\nNo unused <b>${escapeHtml(PAYPAL_ACCOUNT_CATEGORY)}</b> available right now.`,
      { parse_mode: "HTML" },
    );
  }

  userStates.set(ctx.from.id, {
    ...state,
    step: "awaiting_account_claim_qty",
    available,
  });

  return ctx.reply(
    [
      `📦 <b>BULK CLAIM — ${escapeHtml(PAYPAL_ACCOUNT_CATEGORY)}</b>`,
      `────────────────────`,
      `• <b>Available Stock:</b> <code>${available}</code> pcs`,
      `• <b>Enter Quantity:</b> <code>1</code> – <code>${available}</code>`,
    ].join("\n"),
    { parse_mode: "HTML" },
  );
});

bot.hears("👤 Profile", async (ctx) => {
  const userId = ctx.from.id;
  const { data: user } = await supabase
    .from("users")
    .select("*")
    .eq("telegram_id", userId)
    .single();

  const { data: claimedRows, error } = await supabase
    .from("mail_stock")
    .select("claimed_date, email")
    .eq("claimed_by", userId)
    .eq("status", "claimed")
    .not("claimed_date", "is", null);

  if (error) {
    return ctx.reply("❌ Failed to load profile history.", {
      parse_mode: "HTML",
    });
  }

  const totalAccountsTaken = await getUserClaimedAccountCount(userId);

  const dateCountMap = new Map();
  for (const row of claimedRows || []) {
    const d = row.claimed_date;
    dateCountMap.set(d, (dateCountMap.get(d) || 0) + 1);
  }

  const sortedDates = Array.from(dateCountMap.entries()).sort((a, b) =>
    b[0].localeCompare(a[0]),
  );

  const totalTaken = (claimedRows || []).length;

  let historyText = "<i>No emails claimed yet.</i>";
  if (sortedDates.length > 0) {
    historyText = sortedDates
      .map(
        ([dateStr, cnt]) =>
          `• <code>${escapeHtml(formatDhakaReadable(dateStr))}</code> — <b>${cnt}</b> emails`,
      )
      .join("\n");
  }

  const liveUsername = ctx.from.username || user?.username || null;
  const usernameHtml = liveUsername
    ? `<code>@${escapeHtml(liveUsername)}</code>`
    : "<code>N/A</code>";

  const msg = [
    `👤 <b>USER PROFILE</b>`,
    `────────────────────`,
    `• <b>Name:</b> ${escapeHtml(ctx.from.first_name || user?.first_name || "N/A")}`,
    `• <b>Username:</b> ${usernameHtml}`,
    `• <b>User ID:</b> <code>${userId}</code>`,
    `• <b>Total Mail Taken:</b> <code>${totalTaken}</code>`,
    `• <b>Total PayPal Accounts Taken:</b> <code>${totalAccountsTaken}</code>`,
    ``,
    `📅 <b>Date-wise Mail History</b>`,
    historyText,
  ].join("\n");

  return ctx.reply(msg, { parse_mode: "HTML" });
});

// ==================== ADMIN PANEL FLOWS ====================

bot.hears(
  /^🔴 Bot: ON \(Turn OFF\)$|^🟢 Bot: OFF \(Turn ON\)$/,
  async (ctx) => {
    if (!isAdmin(ctx)) return;
    const current = await getBotActive();
    const nextState = !current;
    await setBotActive(nextState);
    const kb = await adminPanelKeyboard();
    return ctx.reply(
      nextState
        ? "🟢 <b>Bot Status: ACTIVE (ON)</b>"
        : "🔴 <b>Bot Status: INACTIVE (OFF)</b>",
      {
        parse_mode: "HTML",
        ...kb,
      },
    );
  },
);

bot.hears("🗂️ Manage Categories", async (ctx) => {
  if (!isAdmin(ctx)) return;
  const { data: cats } = await supabase
    .from("categories")
    .select("id, name")
    .order("name", { ascending: true });

  const lines =
    cats && cats.length > 0
      ? cats
          .map(
            (c, idx) =>
              `${idx + 1}. <b>${escapeHtml(c.name)}</b> <code>(ID: ${c.id})</code>`,
          )
          .join("\n")
      : "<i>No categories found.</i>";

  return ctx.reply(
    [`🗂️ <b>CATEGORIES</b>`, `────────────────────`, lines].join("\n"),
    {
      parse_mode: "HTML",
      ...Markup.inlineKeyboard([
        [Markup.button.callback("➕ Add Category", "adm_add_cat")],
        [Markup.button.callback("➕ Add Sub-category", "adm_add_subcat")],
      ]),
    },
  );
});

bot.action("adm_add_cat", async (ctx) => {
  if (!isAdmin(ctx)) return;
  await ctx.answerCbQuery();
  userStates.set(ctx.from.id, { step: "adm_awaiting_cat_name" });
  return ctx.reply("Enter a new <b>Category</b> name:", { parse_mode: "HTML" });
});

bot.action("adm_add_subcat", async (ctx) => {
  if (!isAdmin(ctx)) return;
  await ctx.answerCbQuery();
  const { data: cats } = await supabase
    .from("categories")
    .select("id, name")
    .order("name", { ascending: true });

  if (!cats || cats.length === 0) {
    return ctx.reply("⚠️ Please create at least one Category first.", {
      parse_mode: "HTML",
    });
  }

  const buttons = cats.map((c) => [
    Markup.button.callback(`📁 ${c.name}`, `adm_pick_cat_sub:${c.id}`),
  ]);

  return ctx.reply("Select parent <b>Category</b> for the new Sub-category:", {
    parse_mode: "HTML",
    ...Markup.inlineKeyboard(buttons),
  });
});

bot.action(/^adm_pick_cat_sub:(\d+)$/, async (ctx) => {
  if (!isAdmin(ctx)) return;
  await ctx.answerCbQuery();
  const categoryId = Number(ctx.match[1]);
  userStates.set(ctx.from.id, {
    step: "adm_awaiting_subcat_name",
    categoryId,
  });
  return ctx.reply("Enter a new <b>Sub-category</b> name:", {
    parse_mode: "HTML",
  });
});

bot.hears("📦 Stock Mail", async (ctx) => {
  if (!isAdmin(ctx)) return;
  const { data: cats } = await supabase
    .from("categories")
    .select("id, name")
    .order("name", { ascending: true });

  if (!cats || cats.length === 0) {
    return ctx.reply("⚠️ Please create Category and Sub-category first.", {
      parse_mode: "HTML",
    });
  }

  const buttons = cats.map((c) => [
    Markup.button.callback(`📁 ${c.name}`, `stock_cat:${c.id}`),
  ]);

  return ctx.reply("📦 Select <b>Category</b> to stock emails:", {
    parse_mode: "HTML",
    ...Markup.inlineKeyboard(buttons),
  });
});

bot.action(/^stock_cat:(\d+)$/, async (ctx) => {
  if (!isAdmin(ctx)) return;
  await ctx.answerCbQuery();
  const catId = Number(ctx.match[1]);

  const { data: subCats } = await supabase
    .from("sub_categories")
    .select("id, name")
    .eq("category_id", catId)
    .order("name", { ascending: true });

  if (!subCats || subCats.length === 0) {
    return ctx.editMessageText(
      "⚠️ No Sub-categories found under this Category.",
      {
        parse_mode: "HTML",
      },
    );
  }

  const buttons = subCats.map((sc) => [
    Markup.button.callback(`📄 ${sc.name}`, `stock_subcat:${sc.id}`),
  ]);

  return ctx.editMessageText("Select <b>Sub-category</b> to stock emails:", {
    parse_mode: "HTML",
    ...Markup.inlineKeyboard(buttons),
  });
});

bot.action(/^stock_subcat:(\d+)$/, async (ctx) => {
  if (!isAdmin(ctx)) return;
  await ctx.answerCbQuery();
  const subCatId = Number(ctx.match[1]);

  const { data: subCat } = await supabase
    .from("sub_categories")
    .select("id, name")
    .eq("id", subCatId)
    .single();

  userStates.set(ctx.from.id, {
    step: "adm_awaiting_stock_mails",
    subCategoryId: subCatId,
    subCategoryName: subCat?.name || "Sub-category",
  });

  return ctx.editMessageText(
    [
      `✉️ <b>Stock Emails — ${escapeHtml(subCat?.name || "Sub-category")}</b>`,
      `────────────────────`,
      `• Send plain text (one email per line)`,
      `• Or upload a <code>.txt</code> or Excel (<code>.xlsx</code>, <code>.xls</code>, <code>.csv</code>) file`,
    ].join("\n"),
    { parse_mode: "HTML" },
  );
});

// ==================== ADMIN STOCK & REMOVE PAYPAL ACCOUNT ====================

bot.hears("➕ Stock Account", async (ctx) => {
  if (!isAdmin(ctx)) return;

  try {
    const currentCount = await getUnusedAccountCount(PAYPAL_ACCOUNT_CATEGORY);
    userStates.set(ctx.from.id, {
      step: "adm_awaiting_stock_accounts",
      accountCategory: PAYPAL_ACCOUNT_CATEGORY,
    });

    return ctx.reply(
      [
        `🔐 <b>Stock Accounts — ${escapeHtml(PAYPAL_ACCOUNT_CATEGORY)}</b>`,
        `────────────────────`,
        `• <b>Table:</b> <code>${PAYPAL_STOCK_TABLE}</code>`,
        `• <b>Current Available Stock:</b> <code>${currentCount}</code> pcs`,
        `• Send plain text (one account per line: <code>mail pass 2fa</code>)`,
        `• Or upload a <code>.txt</code> or Excel (<code>.xlsx</code>, <code>.xls</code>, <code>.csv</code>) file`,
      ].join("\n"),
      { parse_mode: "HTML" },
    );
  } catch (err) {
    console.error("❌ Stock Account error:", err);
    return ctx.reply(
      `❌ <b>Error</b>\n<code>${escapeHtml(err.message || "Unknown error")}</code>`,
      { parse_mode: "HTML" },
    );
  }
});

bot.hears("🧹 Remove Account", async (ctx) => {
  if (!isAdmin(ctx)) return;

  let unusedAccounts = [];
  try {
    unusedAccounts = await getAllUnusedAccounts(PAYPAL_ACCOUNT_CATEGORY);
  } catch (error) {
    console.error("Unused account fetch error:", error);
    return ctx.reply(
      `❌ Failed to load unused accounts.\n<code>${escapeHtml(error.message || "")}</code>`,
      { parse_mode: "HTML" },
    );
  }

  if (!unusedAccounts || unusedAccounts.length === 0) {
    return ctx.reply(
      `ℹ️ No unused accounts to remove in <b>${escapeHtml(PAYPAL_ACCOUNT_CATEGORY)}</b>.`,
      { parse_mode: "HTML" },
    );
  }

  const backupContent = unusedAccounts.map((a) => a.account_data).join("\n");
  const fileName = `unused_paypal_accounts_${getDhakaDateISO()}.txt`;

  return ctx.replyWithDocument(
    { source: Buffer.from(backupContent, "utf-8"), filename: fileName },
    {
      caption: `💾 Backup attached (<code>${unusedAccounts.length}</code> unused PayPal accounts). Confirm deletion below:`,
      parse_mode: "HTML",
      ...Markup.inlineKeyboard([
        [
          Markup.button.callback(
            `✅ Confirm Remove (${unusedAccounts.length})`,
            "rem_acc_confirm",
          ),
        ],
        [Markup.button.callback("❌ Cancel", "rem_cancel")],
      ]),
    },
  );
});

bot.action("rem_acc_confirm", async (ctx) => {
  if (!isAdmin(ctx)) return;
  await ctx.answerCbQuery();

  let removedCount = 0;

  if (paypalStockTableAvailable !== false) {
    const { error, count } = await supabase
      .from(PAYPAL_STOCK_TABLE)
      .delete({ count: "exact" })
      .eq("category_name", PAYPAL_ACCOUNT_CATEGORY)
      .eq("status", "available")
      .is("claimed_by", null);

    if (!error) {
      paypalStockTableAvailable = true;
      removedCount = count || 0;
    } else {
      paypalStockTableAvailable = false;
    }
  }

  if (paypalStockTableAvailable === false) {
    const store = readLocalAccountStore();
    removedCount = store.available.length;
    store.available = [];
    writeLocalAccountStore(store);
  }

  const doneText = `🧹 Removed <code>${removedCount}</code> unused PayPal accounts. Claimed records are untouched.`;
  const msg = ctx.callbackQuery?.message;

  if (msg?.document || msg?.photo) {
    await ctx
      .editMessageCaption(doneText, { parse_mode: "HTML" })
      .catch(() => {});
    return ctx.reply(doneText, { parse_mode: "HTML" });
  }

  return ctx
    .editMessageText(doneText, { parse_mode: "HTML" })
    .catch(() => ctx.reply(doneText, { parse_mode: "HTML" }));
});

bot.on("document", async (ctx) => {
  const userId = ctx.from.id;
  const state = userStates.get(userId);

  if (!isAdmin(ctx) || !state) {
    return;
  }

  if (
    state.step !== "adm_awaiting_stock_mails" &&
    state.step !== "adm_awaiting_stock_accounts"
  ) {
    return;
  }

  const doc = ctx.message.document;
  const fileName = (doc?.file_name || "").toLowerCase();
  const isTxt = fileName.endsWith(".txt");
  const isExcel =
    fileName.endsWith(".xlsx") ||
    fileName.endsWith(".xls") ||
    fileName.endsWith(".csv");

  if (!isTxt && !isExcel) {
    return ctx.reply(
      "⚠️ Only <code>.txt</code> or Excel (<code>.xlsx</code>, <code>.xls</code>, <code>.csv</code>) files are supported.",
      { parse_mode: "HTML" },
    );
  }

  try {
    const fileLink = await ctx.telegram.getFileLink(doc.file_id);
    const buffer = await downloadBufferWithRetry(fileLink.href, 3);

    if (state.step === "adm_awaiting_stock_accounts") {
      let accounts = [];
      if (isTxt) {
        const textContent = buffer.toString("utf-8");
        accounts = extractAccountLines(textContent.split(/\r?\n/));
      } else {
        accounts = extractAccountsFromExcelBuffer(buffer);
      }
      userStates.delete(userId);
      return saveAccountsToCategory(
        state.accountCategory || PAYPAL_ACCOUNT_CATEGORY,
        accounts,
        ctx,
      );
    }

    let mails = [];
    if (isTxt) {
      const textContent = buffer.toString("utf-8");
      mails = extractEmailsFromLines(textContent.split(/\r?\n/));
    } else {
      mails = extractEmailsFromExcelBuffer(buffer);
    }

    userStates.delete(userId);
    return saveMailsToSubCategory(
      state.subCategoryId,
      state.subCategoryName,
      mails,
      ctx,
    );
  } catch (err) {
    console.error("Document stock error:", err);
    return ctx.reply(
      "❌ Network error while downloading file. Please resend the file.",
      {
        parse_mode: "HTML",
      },
    );
  }
});

bot.hears("🗑️ Remove Mail", async (ctx) => {
  if (!isAdmin(ctx)) return;
  const { data: subCats } = await supabase
    .from("sub_categories")
    .select("id, name")
    .order("name", { ascending: true });

  if (!subCats || subCats.length === 0) {
    return ctx.reply("⚠️ No Sub-categories found.", { parse_mode: "HTML" });
  }

  const buttons = [];
  for (const sc of subCats) {
    const unusedCount = await getUnusedMailCount(sc.id);
    buttons.push([
      Markup.button.callback(
        `🗑️ ${sc.name}  •  Unused: ${unusedCount}`,
        `rem_pick:${sc.id}`,
      ),
    ]);
  }

  return ctx.reply(
    [
      `🗑️ <b>REMOVE UNUSED STOCK</b>`,
      `────────────────────`,
      `A backup file of unused emails will be sent before deletion. Claimed emails remain untouched.`,
    ].join("\n"),
    {
      parse_mode: "HTML",
      ...Markup.inlineKeyboard(buttons),
    },
  );
});

bot.action(/^rem_pick:(\d+)$/, async (ctx) => {
  if (!isAdmin(ctx)) return;
  await ctx.answerCbQuery();
  const subCatId = Number(ctx.match[1]);

  const { data: subCat } = await supabase
    .from("sub_categories")
    .select("id, name")
    .eq("id", subCatId)
    .single();

  let unusedMails = [];
  try {
    unusedMails = await getAllUnusedMails(subCatId);
  } catch (error) {
    console.error("Unused mail fetch error:", error);
    return ctx.reply("❌ Failed to load unused emails.", {
      parse_mode: "HTML",
    });
  }

  if (!unusedMails || unusedMails.length === 0) {
    return ctx.reply(
      `ℹ️ No unused emails to remove in <b>${escapeHtml(subCat?.name || "Sub-category")}</b>.`,
      { parse_mode: "HTML" },
    );
  }

  const backupContent = unusedMails.map((m) => m.email).join("\n");
  const safeName = (subCat?.name || "mails").replace(/[^a-zA-Z0-9_-]/g, "_");
  const fileName = `unused_backup_${safeName}_${getDhakaDateISO()}.txt`;

  await ctx.replyWithDocument(
    { source: Buffer.from(backupContent, "utf-8"), filename: fileName },
    {
      caption: `💾 Backup attached (<code>${unusedMails.length}</code> unused emails). Confirm deletion below:`,
      parse_mode: "HTML",
      ...Markup.inlineKeyboard([
        [
          Markup.button.callback(
            `✅ Confirm Remove (${unusedMails.length})`,
            `rem_confirm:${subCatId}`,
          ),
        ],
        [Markup.button.callback("❌ Cancel", "rem_cancel")],
      ]),
    },
  );
});

bot.action(/^rem_confirm:(\d+)$/, async (ctx) => {
  if (!isAdmin(ctx)) return;
  await ctx.answerCbQuery();
  const subCatId = Number(ctx.match[1]);

  const { error, count } = await supabase
    .from("mail_stock")
    .delete({ count: "exact" })
    .eq("sub_category_id", subCatId)
    .eq("status", "available")
    .is("claimed_by", null);

  if (error) {
    return ctx.reply("❌ Failed to remove unused emails.", {
      parse_mode: "HTML",
    });
  }

  const doneText = `🗑️ Removed <code>${count || 0}</code> unused emails. Claimed records are untouched.`;
  const msg = ctx.callbackQuery?.message;

  if (msg?.document || msg?.photo) {
    await ctx
      .editMessageCaption(doneText, { parse_mode: "HTML" })
      .catch(() => {});
    return ctx.reply(doneText, { parse_mode: "HTML" });
  }

  return ctx
    .editMessageText(doneText, { parse_mode: "HTML" })
    .catch(() => ctx.reply(doneText, { parse_mode: "HTML" }));
});

bot.action("rem_cancel", async (ctx) => {
  if (!isAdmin(ctx)) return;
  await ctx.answerCbQuery("Cancelled");
  const msg = ctx.callbackQuery?.message;
  if (msg?.document || msg?.photo) {
    await ctx
      .editMessageCaption("❎ Removal cancelled.", { parse_mode: "HTML" })
      .catch(() => {});
    return ctx.reply("❎ Removal cancelled.", { parse_mode: "HTML" });
  }
  return ctx
    .editMessageText("❎ Removal cancelled.", { parse_mode: "HTML" })
    .catch(() => {});
});

bot.hears("👥 Users List", async (ctx) => {
  if (!isAdmin(ctx)) return;
  const { data: users, error } = await supabase
    .from("users")
    .select("telegram_id, first_name, username, is_blocked, is_approved")
    .order("created_at", { ascending: false })
    .limit(40);

  if (error || !users || users.length === 0) {
    return ctx.reply("No users found.", { parse_mode: "HTML" });
  }

  const buttons = users.map((u) => {
    const badge = u.is_blocked ? "🚫" : u.is_approved ? "✅" : "⏳";
    const label = `${badge} ${u.first_name || "User"} ${
      u.username ? `(@${u.username})` : `(${u.telegram_id})`
    }`;
    return [Markup.button.callback(label, `adm_user:${u.telegram_id}`)];
  });

  return ctx.reply(
    "👥 <b>USERS DIRECTORY</b>\nSelect a user to view detailed history:",
    {
      parse_mode: "HTML",
      ...Markup.inlineKeyboard(buttons),
    },
  );
});

bot.action(/^adm_user:(\d+)$/, async (ctx) => {
  if (!isAdmin(ctx)) return;
  await ctx.answerCbQuery();
  const targetUserId = Number(ctx.match[1]);

  const { data: targetUser } = await supabase
    .from("users")
    .select("*")
    .eq("telegram_id", targetUserId)
    .single();

  const { data: claimedRows } = await supabase
    .from("mail_stock")
    .select("claimed_date")
    .eq("claimed_by", targetUserId)
    .eq("status", "claimed")
    .not("claimed_date", "is", null);

  const totalAcc = await getUserClaimedAccountCount(targetUserId);

  const dateMap = new Map();
  for (const r of claimedRows || []) {
    dateMap.set(r.claimed_date, (dateMap.get(r.claimed_date) || 0) + 1);
  }

  const sorted = Array.from(dateMap.entries()).sort((a, b) =>
    b[0].localeCompare(a[0]),
  );
  const total = (claimedRows || []).length;

  const dateLines =
    sorted.length > 0
      ? sorted
          .map(
            ([d, c]) =>
              `• <code>${escapeHtml(formatDhakaReadable(d))}</code> — <b>${c}</b> emails`,
          )
          .join("\n")
      : "<i>No emails claimed yet.</i>";

  const statusText = targetUser?.is_blocked
    ? "🚫 <b>BLOCKED</b>"
    : targetUser?.is_approved
      ? "✅ <b>APPROVED</b>"
      : "⏳ <b>PENDING APPROVAL</b>";

  const msg = [
    `👤 <b>USER DETAILS</b>`,
    `────────────────────`,
    `• <b>Name:</b> ${escapeHtml(targetUser?.first_name || "N/A")}`,
    `• <b>Username:</b> ${targetUser?.username ? `<code>@${escapeHtml(targetUser.username)}</code>` : "<code>N/A</code>"}`,
    `• <b>User ID:</b> <code>${targetUserId}</code>`,
    `• <b>Status:</b> ${statusText}`,
    `• <b>Total Mails Taken:</b> <code>${total}</code>`,
    `• <b>Total PayPal Accounts Taken:</b> <code>${totalAcc}</code>`,
    ``,
    `📅 <b>Date-wise Mail History</b>`,
    dateLines,
  ].join("\n");

  const actionRow = !targetUser?.is_approved
    ? [
        [
          Markup.button.callback(
            "✅ Approve Access",
            `adm_approve_user:${targetUserId}`,
          ),
        ],
      ]
    : [];

  return ctx.reply(msg, {
    parse_mode: "HTML",
    ...(actionRow.length > 0 ? Markup.inlineKeyboard(actionRow) : {}),
  });
});

bot.hears("🚫 Block / Unblock", async (ctx) => {
  if (!isAdmin(ctx)) return;
  userStates.set(ctx.from.id, { step: "adm_awaiting_block_id" });
  return ctx.reply("Enter the <b>Telegram User ID</b> to block or unblock:", {
    parse_mode: "HTML",
  });
});

// ==================== TEXT INPUT HANDLER ====================

bot.on("text", async (ctx) => {
  const userId = ctx.from.id;
  const text = ctx.message.text;
  const trimmedText = text.trim();
  const state = userStates.get(userId);

  if (!state) {
    return ctx.reply("Please use the menu buttons below.", {
      parse_mode: "HTML",
    });
  }

  if (state.step === "awaiting_claim_qty") {
    const qty = Number(trimmedText);
    if (!Number.isInteger(qty) || qty <= 0) {
      return ctx.reply(
        "❌ Please enter a valid positive number (e.g., <code>10</code>).",
        {
          parse_mode: "HTML",
        },
      );
    }

    await claimMailsAndDeliver(
      ctx,
      state.subCategoryId,
      state.subCategoryName,
      qty,
    );

    const remaining = await getUnusedMailCount(state.subCategoryId);
    userStates.set(ctx.from.id, {
      ...state,
      step: "subcat_options",
      available: remaining,
    });
    return;
  }

  if (state.step === "awaiting_account_claim_qty") {
    const qty = Number(trimmedText);
    if (!Number.isInteger(qty) || qty <= 0) {
      return ctx.reply(
        "❌ Please enter a valid positive number (e.g., <code>5</code>).",
        {
          parse_mode: "HTML",
        },
      );
    }

    await claimAccountsAndDeliver(ctx, PAYPAL_ACCOUNT_CATEGORY, qty);

    const remaining = await getUnusedAccountCount(PAYPAL_ACCOUNT_CATEGORY);
    userStates.set(ctx.from.id, {
      ...state,
      step: "account_options",
      available: remaining,
    });
    return;
  }

  if (state.step === "adm_awaiting_cat_name" && isAdmin(ctx)) {
    userStates.delete(userId);
    const { error } = await supabase
      .from("categories")
      .insert({ name: trimmedText });
    if (error) {
      return ctx.reply("❌ Unable to create category (it may already exist).", {
        parse_mode: "HTML",
      });
    }
    return ctx.reply(`✅ Category <b>${escapeHtml(trimmedText)}</b> added.`, {
      parse_mode: "HTML",
    });
  }

  if (state.step === "adm_awaiting_subcat_name" && isAdmin(ctx)) {
    userStates.delete(userId);
    const { error } = await supabase.from("sub_categories").insert({
      category_id: state.categoryId,
      name: trimmedText,
    });
    if (error) {
      return ctx.reply(
        "❌ Unable to create sub-category (it may already exist).",
        {
          parse_mode: "HTML",
        },
      );
    }
    return ctx.reply(
      `✅ Sub-category <b>${escapeHtml(trimmedText)}</b> added.`,
      {
        parse_mode: "HTML",
      },
    );
  }

  if (state.step === "adm_awaiting_stock_mails" && isAdmin(ctx)) {
    userStates.delete(userId);
    const lines = text.split(/\r?\n/);
    const uniqueMails = extractEmailsFromLines(lines);
    return saveMailsToSubCategory(
      state.subCategoryId,
      state.subCategoryName,
      uniqueMails,
      ctx,
    );
  }

  if (state.step === "adm_awaiting_stock_accounts" && isAdmin(ctx)) {
    userStates.delete(userId);
    const lines = text.split(/\r?\n/);
    const uniqueAccounts = extractAccountLines(lines);
    return saveAccountsToCategory(
      state.accountCategory || PAYPAL_ACCOUNT_CATEGORY,
      uniqueAccounts,
      ctx,
    );
  }

  if (state.step === "adm_awaiting_block_id" && isAdmin(ctx)) {
    userStates.delete(userId);
    const targetId = Number(trimmedText);
    if (!Number.isInteger(targetId)) {
      return ctx.reply("❌ Please enter a valid numeric Telegram User ID.", {
        parse_mode: "HTML",
      });
    }

    const { data: targetUser } = await supabase
      .from("users")
      .select("telegram_id, first_name, is_blocked")
      .eq("telegram_id", targetId)
      .maybeSingle();

    if (!targetUser) {
      return ctx.reply("❌ User not found in database.", {
        parse_mode: "HTML",
      });
    }

    const nextBlocked = !targetUser.is_blocked;
    const { error } = await supabase
      .from("users")
      .update({
        is_blocked: nextBlocked,
        ...(nextBlocked ? {} : { is_approved: true }),
      })
      .eq("telegram_id", targetId);

    if (error) {
      return ctx.reply("❌ Failed to update user status.", {
        parse_mode: "HTML",
      });
    }

    return ctx.reply(
      nextBlocked
        ? `🚫 User <b>${escapeHtml(targetUser.first_name)}</b> (<code>${targetId}</code>) is now <b>BLOCKED</b>.`
        : `✅ User <b>${escapeHtml(targetUser.first_name)}</b> (<code>${targetId}</code>) is now <b>ACTIVE & APPROVED</b>.`,
      { parse_mode: "HTML" },
    );
  }

  return ctx.reply("Please use the menu buttons below.", {
    parse_mode: "HTML",
  });
});

bot.launch().then(() => {
  console.log(`${BOT_TITLE} bot is running...`);
});

process.once("SIGINT", () => bot.stop("SIGINT"));
process.once("SIGTERM", () => bot.stop("SIGTERM"));
