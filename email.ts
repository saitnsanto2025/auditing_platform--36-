"use node";
import { internalAction } from "./_generated/server";
import { v } from "convex/values";

const SMTP2GO_API_KEY = process.env.SMTP2GO_API_KEY!;
const FROM_EMAIL = "Marketing@dcash.africa";
const APP_URL = "https://optimistic-herring-119.convex.app/";

async function sendEmail(to: string, subject: string, htmlBody: string, fromName: string) {
  const response = await fetch("https://api.smtp2go.com/v3/email/send", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({
      api_key: SMTP2GO_API_KEY,
      to: [to],
      sender: `${fromName} <${FROM_EMAIL}>`,
      subject,
      html_body: htmlBody,
    }),
  });

  const result = await response.json();
  if (!result.data?.succeeded) {
    throw new Error(`Failed to send email: ${JSON.stringify(result)}`);
  }
  return result;
}

// Send organization invitation email
export const sendOrganizationInvitationEmail = internalAction({
  args: {
    toEmail: v.string(),
    organizationName: v.string(),
    inviterName: v.string(),
    role: v.string(),
  },
  handler: async (_ctx, args) => {
    const roleLabel = args.role.replace(/_/g, " ").replace(/\b\w/g, (c) => c.toUpperCase());

    const html = `
<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0"/>
  <title>You've Been Invited</title>
</head>
<body style="margin:0;padding:0;background-color:#f4f6f9;font-family:Arial,sans-serif;">
  <table width="100%" cellpadding="0" cellspacing="0" style="background-color:#f4f6f9;padding:40px 0;">
    <tr>
      <td align="center">
        <table width="600" cellpadding="0" cellspacing="0" style="background-color:#ffffff;border-radius:8px;overflow:hidden;box-shadow:0 2px 8px rgba(0,0,0,0.08);">
          <!-- Header -->
          <tr>
            <td style="background-color:#1e3a5f;padding:32px 40px;text-align:center;">
              <h1 style="color:#ffffff;margin:0;font-size:24px;font-weight:700;letter-spacing:0.5px;">
                Auditing Platform
              </h1>
            </td>
          </tr>
          <!-- Body -->
          <tr>
            <td style="padding:40px;">
              <h2 style="color:#1e3a5f;margin:0 0 16px;font-size:20px;">You've Been Invited!</h2>
              <p style="color:#444;font-size:15px;line-height:1.6;margin:0 0 12px;">
                <strong>${args.inviterName}</strong> has invited you to join
                <strong>${args.organizationName}</strong> on the Auditing Platform
                as a <strong>${roleLabel}</strong>.
              </p>
              <p style="color:#444;font-size:15px;line-height:1.6;margin:0 0 32px;">
                Click the button below to access the platform, sign in or create an account,
                and you'll find the invitation waiting for you.
              </p>
              <!-- CTA Button -->
              <table cellpadding="0" cellspacing="0" style="margin:0 auto 32px;">
                <tr>
                  <td style="background-color:#1e3a5f;border-radius:6px;text-align:center;">
                    <a href="${APP_URL}"
                       style="display:inline-block;padding:14px 36px;color:#ffffff;font-size:15px;font-weight:600;text-decoration:none;letter-spacing:0.3px;">
                      Access the Platform →
                    </a>
                  </td>
                </tr>
              </table>
              <p style="color:#888;font-size:13px;line-height:1.6;margin:0;">
                If you weren't expecting this invitation, you can safely ignore this email.
                This invitation will expire in <strong>7 days</strong>.
              </p>
            </td>
          </tr>
          <!-- Footer -->
          <tr>
            <td style="background-color:#f4f6f9;padding:20px 40px;text-align:center;border-top:1px solid #e8ecf0;">
              <p style="color:#aaa;font-size:12px;margin:0;">
                © ${new Date().getFullYear()} Auditing Platform. All rights reserved.
              </p>
            </td>
          </tr>
        </table>
      </td>
    </tr>
  </table>
</body>
</html>`;

    await sendEmail(
      args.toEmail,
      `You've been invited to join ${args.organizationName}`,
      html,
      args.organizationName
    );
  },
});

// Send project collaborator notification email
export const sendProjectCollaboratorEmail = internalAction({
  args: {
    toEmail: v.string(),
    toName: v.string(),
    projectName: v.string(),
    organizationName: v.string(),
    addedByName: v.string(),
    role: v.string(),
  },
  handler: async (_ctx, args) => {
    const roleLabel = args.role.replace(/_/g, " ").replace(/\b\w/g, (c) => c.toUpperCase());

    const html = `
<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0"/>
  <title>Added to Audit Project</title>
</head>
<body style="margin:0;padding:0;background-color:#f4f6f9;font-family:Arial,sans-serif;">
  <table width="100%" cellpadding="0" cellspacing="0" style="background-color:#f4f6f9;padding:40px 0;">
    <tr>
      <td align="center">
        <table width="600" cellpadding="0" cellspacing="0" style="background-color:#ffffff;border-radius:8px;overflow:hidden;box-shadow:0 2px 8px rgba(0,0,0,0.08);">
          <!-- Header -->
          <tr>
            <td style="background-color:#1e3a5f;padding:32px 40px;text-align:center;">
              <h1 style="color:#ffffff;margin:0;font-size:24px;font-weight:700;letter-spacing:0.5px;">
                Auditing Platform
              </h1>
            </td>
          </tr>
          <!-- Body -->
          <tr>
            <td style="padding:40px;">
              <h2 style="color:#1e3a5f;margin:0 0 16px;font-size:20px;">You've Been Added to a Project</h2>
              <p style="color:#444;font-size:15px;line-height:1.6;margin:0 0 12px;">
                Hi <strong>${args.toName}</strong>,
              </p>
              <p style="color:#444;font-size:15px;line-height:1.6;margin:0 0 12px;">
                <strong>${args.addedByName}</strong> has added you to the audit project
                <strong>${args.projectName}</strong> under
                <strong>${args.organizationName}</strong> as a <strong>${roleLabel}</strong>.
              </p>
              <p style="color:#444;font-size:15px;line-height:1.6;margin:0 0 32px;">
                Log in to the platform to view your project and get started.
              </p>
              <!-- CTA Button -->
              <table cellpadding="0" cellspacing="0" style="margin:0 auto 32px;">
                <tr>
                  <td style="background-color:#1e3a5f;border-radius:6px;text-align:center;">
                    <a href="${APP_URL}"
                       style="display:inline-block;padding:14px 36px;color:#ffffff;font-size:15px;font-weight:600;text-decoration:none;letter-spacing:0.3px;">
                      Go to Platform →
                    </a>
                  </td>
                </tr>
              </table>
              <p style="color:#888;font-size:13px;line-height:1.6;margin:0;">
                If you believe this was a mistake, please contact your organization administrator.
              </p>
            </td>
          </tr>
          <!-- Footer -->
          <tr>
            <td style="background-color:#f4f6f9;padding:20px 40px;text-align:center;border-top:1px solid #e8ecf0;">
              <p style="color:#aaa;font-size:12px;margin:0;">
                © ${new Date().getFullYear()} Auditing Platform. All rights reserved.
              </p>
            </td>
          </tr>
        </table>
      </td>
    </tr>
  </table>
</body>
</html>`;

    await sendEmail(
      args.toEmail,
      `You've been added to the project: ${args.projectName}`,
      html,
      args.organizationName
    );
  },
});