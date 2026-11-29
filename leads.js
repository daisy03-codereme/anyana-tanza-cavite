
export default async function handler(req, res) {
  if (req.method !== "POST") {
    res.setHeader("Allow", "POST");

    return res.status(405).json({
      success: false,
      message: "Method not allowed."
    });
  }

  const GOOGLE_SCRIPT_URL =
    process.env.GOOGLE_APPS_SCRIPT_URL;

  if (!GOOGLE_SCRIPT_URL) {
    console.error("Missing Apps Script URL.");

    return res.status(500).json({
      success: false,
      message: "Lead service is not configured."
    });
  }

  try {
    const payload =
      typeof req.body === "string"
        ? JSON.parse(req.body)
        : req.body;

    if (
      !payload ||
      typeof payload !== "object" ||
      Array.isArray(payload)
    ) {
      return res.status(400).json({
        success: false,
        message: "Invalid form submission."
      });
    }

    const upstream = await fetch(GOOGLE_SCRIPT_URL, {
      method: "POST",
      headers: {
        "Content-Type": "text/plain;charset=utf-8"
      },
      body: JSON.stringify(payload),
      redirect: "follow"
    });

    const responseText = await upstream.text();

    let result;

    try {
      result = JSON.parse(responseText);
    } catch (error) {
      console.error("Invalid Apps Script response:", responseText);

      return res.status(502).json({
        success: false,
        message: "Invalid response from lead service."
      });
    }

    if (!upstream.ok || result.success !== true) {
      return res.status(502).json({
        success: false,
        message:
          result.message ||
          "Unable to save your inquiry."
      });
    }

    return res.status(200).json({
      success: true,
      message:
        result.message ||
        "Your inquiry was submitted successfully.",
      leadId: result.leadId || null
    });

  } catch (error) {
    console.error("Lead API error:", error);

    return res.status(500).json({
      success: false,
      message: "Something went wrong. Please try again."
    });
  }
}
