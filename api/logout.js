module.exports = async (req, res) => {
  res.setHeader('Set-Cookie', 'adc_auth=; Path=/; HttpOnly; Secure; SameSite=Lax; Max-Age=0');
  res.writeHead(302, { Location: '/login.html' });
  res.end();
};
