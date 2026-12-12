import "dotenv/config";
import http from "node:http";
import { createRequire } from "node:module";

const require = createRequire(import.meta.url);
const TelegramBot = require("node-telegram-bot-api");

const token = process.env.BOT_TOKEN;
if (!token) {
  console.error("❌ BOT_TOKEN topilmadi. .env faylini tekshiring.");
  process.exit(1);
}

const SITE_URL = "https://create-refarat.onrender.com";

// Tarmoq uzilishlarida bot o'chib qolmasligi uchun polling sozlamalari
const bot = new TelegramBot(token, {
  polling: {
    autoStart: true,
    interval: 1000,
    params: { timeout: 30 }
  }
});

// Tarmoq xatolarini xavfsiz tutib qolish
bot.on("polling_error", (err) => {
  console.log(`📡 Tarmoq/Polling xabari (Kutish): ${err.message || err}`);
});

// Asosiy inline tugmalar (Sayt va Haqida)
const mainKeyboard = {
  reply_markup: {
    inline_keyboard: [
      [
        { text: "🌐 Saytga kirish", url: SITE_URL }
      ],
      [
        { text: "ℹ️ Bot haqida", callback_data: "about_info" },
        { text: "📞 Aloqa / Yordam", callback_data: "contact_info" }
      ]
    ]
  }
};

// Start buyrug'i
bot.onText(/\/start/, async (msg) => {
  const firstName = msg.from?.first_name || "talaba";
  const welcomeText = `🎓 *Assalomu alaykum, ${firstName}!* \n` +
    `*ILHOM AKADEMIK STUDIYA* botiga xush kelibsiz! ✨\n\n` +
    `Bizning platforma talabalar, o‘qituvchilar va tadqiqotchilar uchun akademik ishlarni tezkor, sifatli va avtomatlashtirilgan tarzda tayyorlashga yordam beradi.\n\n` +
    `👇 *Pastdagi tugma orqali to‘g‘ridan-to‘g‘ri saytga o‘ting va kerakli materialni tayyorlang:*`;

  await bot.sendMessage(msg.chat.id, welcomeText, {
    parse_mode: "Markdown",
    ...mainKeyboard
  });
});

// About (Haqida) buyrug'i
bot.onText(/\/about/, async (msg) => {
  await sendAboutMessage(msg.chat.id);
});

// Callback tugmalarini boshqarish
bot.on("callback_query", async (callbackQuery) => {
  const chatId = callbackQuery.message.chat.id;
  const data = callbackQuery.data;

  if (data === "about_info") {
    await sendAboutMessage(chatId);
  } else if (data === "contact_info") {
    const contactText = `📞 *Aloqa va Yordam markazi* \n\n` +
      `Platforma bo‘yicha takliflar, hamkorlik yoki texnik savollar bo‘lsa, bizga bog‘laning:\n\n` +
      `🔹 *Telegram administrator:* @Ilhom_Admin_Support\n` +
      `🔹 *Elektron pochta:* info@ilhom-akademik.uz\n` +
      `🔹 *Saytimiz:* [create-refarat.onrender.com](${SITE_URL})\n\n` +
      `Biz har doim sizga yordam berishdan mamnunmiz! 🤝`;
    
    await bot.sendMessage(chatId, contactText, {
      parse_mode: "Markdown",
      reply_markup: {
        inline_keyboard: [[{ text: "⬅️ Orqaga", callback_data: "back_to_menu" }]]
      }
    });
  } else if (data === "back_to_menu") {
    await bot.sendMessage(chatId, `✨ *Asosiy menyu:*\nQuyidagi tugmalar orqali xizmatlardan foydalaning:`, {
      parse_mode: "Markdown",
      ...mainKeyboard
    });
  }

  bot.answerCallbackQuery(callbackQuery.id).catch(() => {});
});

// Haqida xabarini yuborish funksiyasi
async function sendAboutMessage(chatId) {
  const aboutText = `ℹ️ *ILHOM AKADEMIK STUDIYA HAQIDA* 🎓\n\n` +
    `*Ilhom Akademik Studiya* — bu talabalar, o‘quvchilar va ilmiy izlanuvchilar uchun zamonaviy intellektual yordamchi platformadir. Biz bilan murakkab akademik hujjatlarni bir necha daqiqada shakllantira olasiz.\n\n` +
    `🚀 *Bizning platformada nimalar qila olasiz?*\n` +
    `• 📄 *Referat* — Har qanday mavzuda chuqur tahliliy referatlar\n` +
    `• 📊 *Taqdimot (PowerPoint)* — Vizual va tuzilmaviy tayyor slaydlar\n` +
    `• 📘 *Kurs ishi & Mustaqil ish* — Reja, kirish, boblar va xulosasi bilan\n` +
    `• 📑 *Tezis & Maqola* — Ilmiy talablarga mos tuzilgan ilmiy ishlar\n` +
    `• 📖 *Glossary, Test & Krossvord* — O‘quv jarayoni uchun amaliy materiallar\n\n` +
    `🎯 *Nega aynan biz?*\n` +
    `✅ 100% o‘zbek tilida, imlo qoidalariga rioya qilingan holda\n` +
    `✅ Vaqtingizni 10 barobargacha tejaydi\n` +
    `✅ Tayyor .docx va .pptx formatlarida yuklab olish imkoniyati\n\n` +
    `🔗 *Rasmiy saytimiz:* [create-refarat.onrender.com](${SITE_URL})`;

  await bot.sendMessage(chatId, aboutText, {
    parse_mode: "Markdown",
    reply_markup: {
      inline_keyboard: [
        [{ text: "🌐 Saytga o‘tish", url: SITE_URL }],
        [{ text: "⬅️ Asosiy menyu", callback_data: "back_to_menu" }]
      ]
    }
  });
}

// Har qanday boshqa matnga javob berish
bot.on("message", async (msg) => {
  if (!msg.text || msg.text.startsWith("/")) return;

  await bot.sendMessage(
    msg.chat.id,
    `Barcha akademik bo‘limlar va xizmatlar saytimizda mavjud. Havolaga kirib, o‘zingizga kerakli narsani tezda tayyorlab oling:\n\n🔗 ${SITE_URL}`,
    mainKeyboard
  );
});

console.log("🤖 Ilhom Akademik Studiya boti ishga tushdi (/start & /about)...");

const PORT = Number(process.env.PORT) || 3000;
http.createServer((req, res) => {
  res.writeHead(200, { "Content-Type": "text/plain" });
  res.end("Bot is running!");
}).listen(PORT, () => {
  console.log(`Server ${PORT}-portda ishga tushdi`);
});