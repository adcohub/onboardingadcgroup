const crypto = require('crypto');

module.exports = async (req, res) => {
  if (req.method !== 'POST') {
    res.status(405).end();
    return;
  }

  const { email, password } = req.body || {};

  if (email === process.env.LOGIN_EMAIL && password === process.env.LOGIN_PASSWORD) {
    const token = crypto
      .createHmac('sha256', process.env.SESSION_SECRET)
      .update('adc-authenticated')
      .digest('hex');
    res.setHeader(
      'Set-Cookie',
      `adc_auth=${token}; Path=/; HttpOnly; Secure; SameSite=Lax; Max-Age=28800`
    );
    res.writeHead(302, { Location: '/' });
    res.end();
    return;
  }

  res.writeHead(302, { Location: '/login.html?error=1' });
  res.end();
};
