function doGet(e) {
  const role = (e && e.parameter && e.parameter.role) || '';
  const page = role === 'agent' ? 'Agent' : (role === 'leader' ? 'Leader' : 'index');
  const template = HtmlService.createTemplateFromFile(page);
  template.appBaseUrl = getWebAppBaseUrl_();
  template.newTicketFormUrl = getNewTicketFormUrl_();

  return template
    .evaluate()
    .setTitle('OPS Ticket Portal');
}
