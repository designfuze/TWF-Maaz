
export default async function handler(req, res) {
  // CORS settings
  res.setHeader("Access-Control-Allow-Origin", "*");
  res.setHeader("Access-Control-Allow-Methods", "GET, POST, OPTIONS");
  res.setHeader("Access-Control-Allow-Headers", "Content-Type");

  // Handle browser preflight
  if (req.method === "OPTIONS") {
    return res.status(200).end();
  }

  // Allow POST requests only
  if (req.method !== "POST") {
    return res.status(405).json({
      success: false,
      message: "Method not allowed. Please use POST."
    });
  }

  try {
    // Apps Script deployment URL from Vercel Environment Variables
    const GAS_URL = process.env.GAS_WEB_APP_URL;

    if (!GAS_URL) {
      return res.status(500).json({
        success: false,
        message: "GAS_WEB_APP_URL is not configured in Vercel."
      });
    }

    // Forward request to Google Apps Script
    const response = await fetch(GAS_URL, {
      method: "POST",
      headers: {
        "Content-Type": "application/json"
      },
      body: JSON.stringify(req.body)
    });

    // Read Apps Script response
    const responseText = await response.text();

    let data;

    try {
      data = JSON.parse(responseText);
    } catch (error) {
      console.error("Invalid JSON from Apps Script:", responseText);

      return res.status(502).json({
        success: false,
        message: "Invalid response received from Google Apps Script."
      });
    }

    // Return backend response to frontend
    return res.status(200).json(data);

  } catch (error) {
    console.error("TWF API Error:", error);

    return res.status(500).json({
      success: false,
      message: "Unable to connect to the Google Apps Script backend.",
      error: error.message
    });
  }
}
