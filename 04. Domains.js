function listDomains() 
{
  var response = AdminDirectory.Domains.list(CUST_ID)
  var domains = response.domains;
  var output = [["domain","type","Mail Enabled", "MX", "SPF", "DKIM", "DMARC"]]
  var type, mx, spf, dkim, dmarc, domainAliases, domain, domainAlias;
  // Run through the domains
  for (var i = 0; i < domains.length; i++) 
  {
    domain = domains[i];
    domainName = domain.domainName;
    console.log("domain :"+domainName);
    if (domain.isPrimary) {type = "primary";} else {type="secondary";}
    mx = nslookup(domainName, 'MX', 'none');
    if (mx=="") {mx = "No Records Found"}
    spf = nslookup(domainName, 'TXT', 'spf');
    if (spf=="") {spf = "No Records Found"}
    dkim = nslookup(`${DKIM_PREFIX}._domainkey.${domainName}`, 'TXT', 'dkim');
    if (dkim=="") {dkim = "No Records Found"}
    dmarc = nslookup(`_dmarc.${domainName}`, 'TXT', 'dmarc');
    if (dmarc=="") {dmarc = "No Records Found"}
    output.push([domainName,type,"",mx,spf,dkim,dmarc]);
    if (domain.domainAliases)
  	{
     domainAliases = domain.domainAliases;
     for (var j = 0; j < domainAliases.length; j++) 
     {
       domainAlias = domainAliases[j].domainAliasName;
       console.log("domain :"+domainAlias); 
       type = "alias";
       mx = nslookup(domainAlias, 'MX', 'none');
       if (mx=="") {mx = "No Records Found"}
       spf = nslookup(domainAlias, 'TXT', 'spf');
       if (spf=="") {spf = "No Records Found"}
       dkim = nslookup(`${DKIM_PREFIX}._domainkey.${domainAlias}`, 'TXT', 'dkim');
       if (dkim=="") {dkim = "No Records Found"}
       dmarc = nslookup(`_dmarc.${domainAlias}`, 'TXT', 'dmarc');
       if (dmarc=="") {dmarc = "No Records Found"}
       output.push([domainAlias,type,"",mx,spf,dkim,dmarc]);
     }
    }
  }
  var sheet = SpreadsheetApp.openById(MASTER_SHEET_ID).getSheetByName('Domains');
   if (!sheet) 
  {
    sheet = createSheet('Domains');
  }
  sheet.clearContents();
  sheet.getRange(1, 1, output.length, output[0].length).setValues(output);
}


function lookupDomain(domain)
{
  domain = "mediamonks.com";
  console.log("domain :"+domain);
  console.log("MX");
  console.log(nslookup(domain, 'MX', 'none'));
  console.log("SPF");
  console.log(nslookup(domain, 'TXT', 'spf'));
  console.log("DKIM "+DKIM_PREFIX );
  console.log(nslookup(`${DKIM_PREFIX}._domainkey.${domain}`, 'TXT', 'dkim'));
  console.log("DMARC");
  console.log(nslookup(`_dmarc.${domain}`, 'TXT', 'dmarc'));
}

function parseDomains() {
  var sheet = SpreadsheetApp.openById(MASTER_SHEET_ID).getSheetByName('SPF/DKIM/DMARC');
  if (!sheet) {
    sheet = createSheet('SPF/DKIM/DMARC');
    sheet.appendRow(['Domain','MX',
    'SPF Record',
    `DKIM Record (e.g. ${dkimPrefix}._domainkey)`,
    'DMARC Record'
  ])
    sheet.appendRow(['Enter your mail domains, one per row']);
    return;
  }
  const data = sheet.getDataRange().getValues();
  let output = [[
    'Domain',	
    'MX',
    'SPF Record',
    `DKIM Record (e.g. ${dkimPrefix}._domainkey)`,
    'DMARC Record'
  ]];
  for (let i = 1; i < data.length; i++) {
    let rootDomain = data[i][0];
    let dnsSettings = [];
    Logger.log(rootDomain)
    dnsSettings.push(nslookup(rootDomain, 'MX', 'none'));
    dnsSettings.push(nslookup(rootDomain, 'TXT', 'spf'));
    dnsSettings.push(nslookup(`${dkimPrefix}._domainkey.${rootDomain}`, 'TXT', 'dkim'));
    dnsSettings.push(nslookup(`_dmarc.${rootDomain}`, 'TXT', 'dmarc'));
    output.push(dnsSettings);
  }
  sheet.getRange(2, 2, output.length, 4).setValues(output);
}

function nslookup(domain, type, filter) {
  const url = `https://cloudflare-dns.com/dns-query?name=${domain}&type=${type}`;
  const regex = {spf: /v=spf1.*/i, dkim: /v=dkim.*/i, dmarc: /v=dmarc.*/i, none: /.*/};
  const result = UrlFetchApp.fetch(url,{muteHttpExceptions:true, headers:{accept: 'application/dns-json'}});
  const code = result.getResponseCode();
  const response = result.getContentText();
  if (code !== 200) {
    throw new Error(response.message);
  }
  const resultData = JSON.parse(response);
  if (!resultData.Answer) return '';
  const answer = resultData.Answer.map(answer => answer.data);
  const filtered = answer.filter(r => r.match(regex[filter]));
  return (filtered.join('\n'));
}













