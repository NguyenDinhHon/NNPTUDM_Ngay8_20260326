const nodemailer = require("nodemailer");


const transporter = nodemailer.createTransport({
    host: process.env.MAILTRAP_HOST || "sandbox.smtp.mailtrap.io",
    port: Number(process.env.MAILTRAP_PORT || 2525),
    secure: false, // Use true for port 465, false for port 587
    auth: {
        user: process.env.MAILTRAP_USER || "",
        pass: process.env.MAILTRAP_PASS || "",
    },
});
module.exports = {
    sendMail: async function (to,url) {
        const info = await transporter.sendMail({
            from: process.env.MAIL_FROM || 'no-reply@example.com',
            to: to,
            subject: "reset password URL",
            text: "click vao day de doi pass", // Plain-text version of the message
            html: "click vao <a href="+url+">day</a> de doi pass", // HTML version of the message
        });

        console.log("Message sent:", info.messageId);
    },
    sendAccountPasswordMail: async function (to, username, password) {
        const info = await transporter.sendMail({
            from: process.env.MAIL_FROM || 'no-reply@example.com',
            to: to,
            subject: "Tai khoan cua ban da duoc tao",
            text: `Xin chao ${username}, mat khau tam thoi cua ban la: ${password}`,
            html: `<p>Xin chao <b>${username}</b>,</p><p>Mat khau tam thoi cua ban la: <b>${password}</b></p><p>Vui long doi mat khau sau khi dang nhap.</p>`,
        });

        console.log("Account email sent:", info.messageId);
    }
}
