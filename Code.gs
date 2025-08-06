function onFormSubmit(e) {
  const sheet =
    SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Form responses 1"); // Make sure this matches your sheet name!
  const row = e.range.getRow();

  // Define column numbers based on our sheet setup in Stage 1
  const positiveFeedbackCol = 2; // Column B
  const improvementFeedbackCol = 3; // Column C
  const sentimentCol = 4; // Column D
  const themesCol = 5; // Column E
  const summaryCol = 6; // Column F

  const positiveFeedback = sheet.getRange(row, positiveFeedbackCol).getValue();
  const improvementFeedback = sheet
    .getRange(row, improvementFeedbackCol)
    .getValue();
  const combinedFeedback = `Positive Feedback: ${positiveFeedback}\n\nAreas for Improvement: ${improvementFeedback}`;

  // This will call the analysis function. It will fail for now, which is expected.
  const analysis = analyzeFeedbackWithOpenAI(combinedFeedback);

  // The script will write the results (or error messages) to the sheet.
  sheet.getRange(row, sentimentCol).setValue(analysis.sentiment);
  sheet.getRange(row, themesCol).setValue(analysis.themes);
  sheet.getRange(row, summaryCol).setValue(analysis.summary);
}

function analyzeFeedbackWithOpenAI(feedback) {
  // This line will look for the API key. Since we haven't added it, this will return 'null'.
  const apiKey =
    PropertiesService.getScriptProperties().getProperty("OPENAI_API_KEY");
  const apiUrl = "https://api.openai.com/v1/chat/completions";

  // If there is no API key, we can stop early and return an error message.
  if (!apiKey) {
    console.error("OpenAI API Key is missing from Script Properties.");
    return {
      sentiment: "Error: API Key Missing",
      themes: "Error: API Key Missing",
      summary: "Please add the OpenAI API key in the script settings.",
    };
  }

  const payload = {
    model: "gpt-3.5-turbo",
    messages: [
      {
        role: "system",
        content:
          "You are an expert at analyzing user feedback. For the following feedback, please provide: 1. The overall sentiment as a single word (Positive, Neutral, or Negative). 2. The key themes as a comma-separated list. 3. A concise one-sentence summary of the feedback. Format your response as a valid JSON object with the keys 'sentiment', 'themes', and 'summary'.",
      },
      {
        role: "user",
        content: feedback,
      },
    ],
    response_format: { type: "json_object" },
  };

  const options = {
    method: "post",
    contentType: "application/json",
    headers: { Authorization: "Bearer " + apiKey },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true, // This prevents the script from halting on an error
  };

  try {
    const response = UrlFetchApp.fetch(apiUrl, options);
    const responseCode = response.getResponseCode();
    const responseBody = response.getContentText();

    if (responseCode === 200) {
      const jsonResponse = JSON.parse(responseBody);
      const analysisContent = jsonResponse.choices[0].message.content;
      return JSON.parse(analysisContent);
    } else {
      console.error(
        `OpenAI API returned an error. Code: ${responseCode}. Response: ${responseBody}`
      );
      return {
        sentiment: "Error: API Call Failed",
        themes: `Code: ${responseCode}`,
        summary: responseBody,
      };
    }
  } catch (error) {
    console.error("Error calling OpenAI API:", error);
    return {
      sentiment: "Error",
      themes: "Error",
      summary: "A script error occurred.",
    };
  }
}
