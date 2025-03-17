/*
 * (C) 2022, 2025 HCL America Inc, All rights reserved
 */

import './index.css';

const wopiClient = 'https://office.projectkeep.io';
const wopiHost = 'https://frascati.projectkeep.io';
let coolUrl = 'https://office.projectkeep.io/browser/c177c64c3d/cool.html?';

const extensions = {
  docx: 'ms-word',
  xlsx: 'ms-excel',
  pptx: 'ms-powerPoint'
};

const login = (un, pwd) => {
  fetch('/api/v1/auth', {
    method: 'POST',
    headers: {
      'Content-Type': 'application/json'
    },
    body: JSON.stringify({ username: un, password: pwd })
  })
    .then((response) => response.json())
    .then((json) => extractCredentials(json))
    .catch((err) => console.error(err));
};

const extractCredentials = (json) => {
  if (json.bearer) {
    let bearer = json.bearer;
    window.bearer = bearer;
    statusMsg('Login successful');
    document.getElementById('credentials').style.display = 'none';
    document.getElementById('doclists').style.display = 'block';
    loadDocLists();
  } else {
    statusMsg('Login failed');
  }
};

const formLogin = () => {
  let username = document.getElementById('username-input').value;
  let password = document.getElementById('password-input').value;
  login(username, password);
};

const statusMsg = (statusText) => {
  document.getElementById('message').innerHTML = statusText;
};

const loadDocLists = () => {
  statusMsg('Fetching document lists...');
  let url = '/api/v1/lists/Office?dataSource=demo';

  document.body.style.cursor = 'progress';

  fetch(url, {
    method: 'GET',
    headers: {
      Authorization: 'Bearer ' + window.bearer
    }
  })
    .then((res) => {
      if (!res.ok) {
        throw new Error(res.statusText);
      }
      return res.json();
    })
    .then((json) => {
      let docList = document.getElementById('doclist');
      json.forEach((doc) => {
        let row = document.createElement('tr');
        let col1 = document.createElement('td');
        col1.appendChild(document.createTextNode(doc.Subject));
        row.appendChild(col1);
        let actual = Array.isArray(doc.Dateien) ? doc.Dateien : [doc.Dateien];
        let cur = 0;
        actual.forEach((file) => {
          if (cur > 0) {
            row = document.createElement('tr');
            col1 = document.createElement('td');
            col1.appendChild(document.createTextNode(''));
            row.appendChild(col1);
          }
          let col2 = document.createElement('td');
          appendOfficeLink(col2, doc['@unid'], file);
          row.appendChild(col2);
          let col3 = document.createElement('td');
          appendWopiLink(col3, doc['@unid'], file);
          row.appendChild(col3);
          docList.appendChild(row);
          cur++;
        });
      });
      statusMsg('Document lists loaded');
    })
    .catch((err) => {
      statusMsg('Failure: ' + err.message);
      console.error(err);
    })
    .finally(() => (document.body.style.cursor = 'default'));
};

const appendOfficeLink = (parent, unid, fileName) => {
  const fext = fileName.split('.').pop();
  if (!extensions[fext]) {
    parent.appendChild(document.createTextNode('./.'));
    return;
  }
  const officeLink = document.createElement('a');
  officeLink.href = `${extensions[fext]}:ofe|u|${wopiHost}/api/webdav-v1/attachment/demo/${unid}/${fileName}`;
  officeLink.appendChild(document.createTextNode(fileName));
  parent.appendChild(officeLink);
};

const appendWopiLink = (parent, unid, fileName) => {
  const wopiLink = document.createElement('a');
  wopiLink.addEventListener('click', (e) => {
    e.preventDefault();
    launchWopi(unid, fileName);
  });
  wopiLink.href = '#';
  wopiLink.appendChild(document.createTextNode(fileName));
  parent.appendChild(wopiLink);
};

const launchWopi = (unid, fileName) => {
  fetch(`/api/wopi/filetoken?dataSource=demo`, {
    method: 'POST',
    headers: {
      'Content-Type': 'application/json',
      Authorization: 'Bearer ' + window.bearer
    },
    body: JSON.stringify({
      dataSource: 'demo',
      unid: unid,
      fileName: fileName
    })
  })
    .then((res) => {
      if (!res.ok) {
        throw new Error(res.statusText);
      }
      return res.json();
    })
    .then((json) => {
      const file_id = json.file_id;
      const file_token = json.access_token;
      const wopiUrl = `${coolUrl}WOPISrc=${wopiHost}/api/wopi/files/${file_id}`;
      const form = document.getElementById('wopiform');
      form.action = wopiUrl;
      const token = document.getElementById('access_token');
      token.value = file_token;
      form.submit();
    })
    .catch((err) => {
      statusMsg('Failure: ' + err.message);
      console.error(err);
    });
};

const queryWopi = (wopiClient) => {
  fetch(`${wopiClient}/hosting/discovery`, {
    method: 'GET'
  })
    .then((res) => {
      if (!res.ok) {
        throw new Error(res.statusText);
      }
      return res.text();
    })
    .then((text) => {
      const parser = new DOMParser();
      const xmlDoc = parser.parseFromString(text, 'application/xml');
      const actions = xmlDoc.getElementsByTagName('action');
      if (actions.length > 0) {
        const urlsrc = actions[0].getAttribute('urlsrc');
        console.log('urlsrc:', urlsrc);
        coolUrl = urlsrc;
        statusMsg(`Wopi URL: ${coolUrl}`);
      } else {
        throw new Error('No action elements found');
      }
    })
    .catch((err) => {
      statusMsg('Failure: ' + err.message);
      console.error(err);
    });
};

const bootstrap = () => {
  let login_button = document.getElementById('login-btn');
  login_button.addEventListener('click', formLogin);
  queryWopi(wopiClient);
};

if (document.readyState != 'loading') {
  bootstrap();
} else {
  document.addEventListener('DOMContentLoaded', bootstrap);
}
