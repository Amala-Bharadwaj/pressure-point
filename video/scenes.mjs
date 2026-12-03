import { fileURLToPath } from "node:url";

const upload = fileURLToPath(new URL("../public/samples/startup-runway.xlsx", import.meta.url));

const scrollTo = (page, selector, block = "start", offset = 0) =>
  page.evaluate(([s, b, o]) => {
    const top = document.querySelector(s).getBoundingClientRect().top + window.scrollY;
    const target = b === "center" ? top - window.innerHeight / 2 : top;
    window.scrollTo({ top: target + o, behavior: "smooth" });
  }, [selector, block, offset]);

const toTop = page => page.evaluate(() => window.scrollTo({ top: 0, behavior: "smooth" }));
const row = (page, text) => page.locator("svg.tornado .row", { hasText: text });

async function slide(page, values, pause = 700) {
  for (const v of values) {
    await page.locator("#pct").fill(String(v));
    await page.dispatchEvent("#pct", "input");
    await page.waitForTimeout(pause);
  }
}

export default {
  title: "Pressure Point (Creators AI Winter Challenge)",
  root: "../dist",
  base: "/pressure-point/",
  settle: 2000,
  scenes: [
    {
      seconds: 13,
      say: "Someone hands you a financial model and asks you to defend its answer. It has dozens of assumptions. Which ones actually matter? Excel can't tell you without hours of manual work.",
      action: async page => {
        await page.waitForTimeout(6000);
        await page.locator("#dropzone").hover();
      },
    },
    {
      seconds: 13,
      say: "This is Pressure Point. A startup runway model is already loaded. Its answer is 29.8 months of runway. The chart ranks every input by how far it moves that number.",
      action: async page => {
        await page.mouse.move(5, 5);
        await scrollTo(page, ".workspace", "start", -12);
        await page.waitForTimeout(3000);
        await row(page, "Monthly salary per person").hover();
      },
    },
    {
      seconds: 13,
      say: "Blue means the input went down, orange means it went up. Salary and headcount matter most. A twenty percent change swings runway between 23 and 40 months. Office rent barely registers.",
      action: async page => {
        await page.waitForTimeout(5500);
        await row(page, "Office rent per month").hover();
      },
    },
    {
      seconds: 18,
      say: "Now the interesting one. Fifth on the list is a 3 percent payroll growth rate. It isn't in the assumptions sheet. Someone typed it inside 59 formulas. When I click it, the sheet jumps to those cells and highlights the path to runway.",
      action: async page => {
        await row(page, "3% in Payroll").hover();
        await page.waitForTimeout(6500);
        await row(page, "3% in Payroll").click();
        await page.mouse.move(900, 600);
      },
    },
    {
      seconds: 10,
      say: "At 2.4 percent, runway is 35 months. At 3.6 percent, it's 26.4. That hidden number moves the answer more than churn does.",
      action: async page => {
        await scrollTo(page, "#detail", "center", 60);
      },
    },
    {
      seconds: 11,
      say: "I can push every input harder with this slider. At forty percent, that same payroll growth swings runway from 24 to 44 months.",
      action: async page => {
        await scrollTo(page, ".workspace", "start", 40);
        await page.waitForTimeout(1200);
        await page.locator("#pct").hover();
        await slide(page, [25, 30, 35, 40]);
        await page.mouse.move(5, 5);
      },
    },
    {
      seconds: 14,
      say: "It works on other models too. Here's a mortgage with a payment of $3,087.94. Home price and interest rate lead. A hidden 20 percent threshold for mortgage insurance only pushes the payment up.",
      action: async page => {
        await slide(page, [20], 100);
        await toTop(page);
        await page.waitForTimeout(700);
        await page.click("#samples button:has-text('Mortgage')");
        await page.waitForTimeout(1200);
        await scrollTo(page, ".workspace", "start", -12);
        await page.waitForTimeout(5500);
        await row(page, "20% in Mortgage").hover();
      },
    },
    {
      seconds: 11,
      say: "And a discounted cash flow valuation. Enterprise value is about four million dollars, and it hinges on the EBITDA margin and the discount rate.",
      action: async page => {
        await page.mouse.move(5, 5);
        await toTop(page);
        await page.waitForTimeout(700);
        await page.click("#samples button:has-text('DCF')");
        await page.waitForTimeout(1200);
        await scrollTo(page, ".workspace", "start", -12);
      },
    },
    {
      seconds: 12,
      say: "To use your own model, drop an Excel file here or browse for one. I'll upload a copy of the runway model. It's read right here in the browser.",
      action: async page => {
        await toTop(page);
        await page.waitForTimeout(800);
        await page.locator("#dropzone").hover();
        await page.waitForTimeout(4500);
        await page.setInputFiles("#file", upload);
        await page.waitForTimeout(2500);
        await page.mouse.move(5, 5);
        await scrollTo(page, ".workspace", "start", -12);
      },
    },
    {
      seconds: 7,
      say: "I can click any formula cell to analyse it instead. Here's cash after twelve months.",
      action: async page => {
        await page.waitForTimeout(2500);
        await page.locator("#grid td", { hasText: "$1,072,139" }).click();
      },
    },
    {
      seconds: 11,
      say: "Under the hood, it reads the formulas, traces each one back to its inputs, and recalculates the real spreadsheet in your browser. Nothing leaves your machine.",
      action: async page => {
        await page.waitForTimeout(1500);
        await row(page, "Starting cash").click();
        await page.waitForTimeout(1000);
        await scrollTo(page, "#detail", "center", 40);
      },
    },
    {
      seconds: 10,
      say: "One limit: it moves one input at a time, so it misses effects that only show up when inputs move together.",
      action: async page => {
        await page.evaluate(() => window.scrollTo({ top: document.body.scrollHeight, behavior: "smooth" }));
      },
    },
    {
      seconds: 7,
      say: "That's Pressure Point. Find the assumptions that matter before someone else does. The code is on GitHub.",
      action: async page => {
        await toTop(page);
      },
    },
  ],
};
