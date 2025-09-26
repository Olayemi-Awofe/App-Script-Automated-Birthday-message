function sendBirthdayMails() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  var data = sheet.getDataRange().getValues();
  var today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "MM-dd");

  for (var i = 1; i < data.length; i++) {
    var name = data[i][0];
    var email = data[i][1];
    var dob = Utilities.formatDate(new Date(data[i][4]), Session.getScriptTimeZone(), "MM-dd");

    if (dob === today) {   // check if today matches DOB
      var subject = "Happy Birthday, " + name + "!" + " From your Team";

      var htmlMessage = `
        <div style="font-family: Arial, sans-serif; color:#333; max-width:600px; margin:auto; line-height:1.6; border:1px solid #eee; padding:20px; border-radius:8px;">
          
          <!-- Logo -->
          <div style="text-align:center; margin-bottom:20px;">
            <img src="https://drive.google.com/uc?export=view&id=12lkqraUB0XDTPHdsN8kVnH_FPHoZ-unp" alt="Company Logo" style="max-width:200px;"/>
          </div>
          
          <!-- Body -->
          <p>Dear <b>${name}</b>,</p>
          
          <p>On behalf of the entire Best Technologies LTD team, <b>we celebrate you today!</b> 🎂✨</p>
          
          <p>Your dedication, positive energy, and contributions mean so much to us, and we’re grateful to have you as part of our family.</p>
          
          <p><i>May this new year of your life bring you joy, peace, good health, and success in all that you do.</i>  
          We wish you nothing but the very best.</p>
          
          <p>Once again, <b>Happy Birthday from all of us!</b> 🎉💐</p>
          
          <p style="margin-top:30px;">Warm regards,<br>
          <b>Best Technologies LTD</b></p>
          
          <!-- Birthday Card -->
          <div style="text-align:center; margin:30px 0;">
            <img src="https://drive.google.com/uc?export=view&id=1Xh6cgjA35im_Qp7qMGE2iaZ2t5H4uCYJ" alt="Happy Birthday Card" style="max-width:100%; border-radius:8px;"/>
          </div>
          
          <!-- Footer -->
          <hr style="margin:30px 0; border:none; border-top:1px solid #ddd;">
          <div style="font-size:12px; color:#777; text-align:center;">
            <p><b>BEST TECHNOLOGIES LTD</b></p>
            <p>The Knowledge Hub, Ibadan</p>
            <p>Email: hello@besttechnologies.com | Phone: +2348025321179</p>
            <p style="margin-top:10px;">“Building People, Driving Innovation”</p>
          </div>
        </div>
      `;
                    
      MailApp.sendEmail({
        to: email,
        subject: subject,
        htmlBody: htmlMessage
      });
    }
  }
}
