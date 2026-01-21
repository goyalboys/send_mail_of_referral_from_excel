function sendReferralEmailsFromNewSheet() {

  // ✅ New Google Sheet ID
  var sheetId = "11MCMmQpDOqxybDczzT7ffXpqXp0h729MYLoLiz50duI";

  // ✅ File to attach
  var fileId  = "11LXY7_AMANBi_oSQskZIYk-GN5eNDecz";

  // Open Sheet & get data
  var sheet = SpreadsheetApp.openById(sheetId).getSheets()[0];
  var data  = sheet.getDataRange().getValues();
  Logger.log(data);
  // Get attachment file
  var attachment = DriveApp.getFileById(fileId);

  // Loop through rows
  for (var i = 0; i < data.length; i++) {
    Logger.log(data[i]);

    var email  = data[i][1];
    var name   = data[i][0];
    var status = data[i][2];

    // Skip if empty or already sent
    if (!email || status === "SENT") continue;

    var htmlBody = `
      <p>Hi <b>${name || "there"}</b>,</p>

      <p>I hope you’re doing well.</p>

      <p>
        I’m reaching out with a sincere request. I’m currently exploring new opportunities where I can apply my
        <b>3+ years of backend development experience</b> (<b>Node.js, MERN stack, AWS</b>) to build
        <b>scalable and impactful systems</b>.
      </p>

      <p>
        I genuinely admire your professional journey, and I believe insights and support from experienced professionals
        like you can make a meaningful difference.
      </p>

      <p>
        If there is any suitable opening at your organization, I would be extremely grateful for a referral.
        If not, even a connection or guidance toward the right person in your network would mean a lot to me.
      </p>

      <p>
        Thank you so much for your time and kindness.
      </p>

      <p style="margin-top:20px;">
        Warm regards,<br>
        <b>Vineet Goyal</b><br>
        Backend Developer (Node.js | MERN | AWS)
      </p>
    `;

    // Send email
    MailApp.sendEmail({
      to: email,
      subject: "Referral Request | Backend Developer (3+ Years Experience)",
      htmlBody: htmlBody,
      attachments: [attachment]
    });

    // Mark as SENT in Sheet
    sheet.getRange(i + 1, 3).setValue("SENT");
  }
}
