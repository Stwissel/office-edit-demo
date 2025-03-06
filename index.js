/*
 * (C) 2022, 2025 HCL America Inc, All rights reserved
 */

const wopiClient = 'https://office.projectkeep.io/';
const wopiHost = 'https://frascati.projectkeep.io/';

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
        let li = document.createElement('li');
        li.appendChild(document.createTextNode(doc.Subject));
        let ul = document.createElement('ul');
        let actual = Array.isArray(doc.Dateien) ? doc.Dateien : [doc.Dateien];
        actual.forEach((file) => {
          let li2 = document.createElement('li');
          if (file.endsWith('.docx')) {
            let a = document.createElement('a');
            a.href = `ms-word:ofe|u|https://frascati.projectkeep.io/api/webdav-v1/attachment/demo/${doc['@unid']}/${file}`;
            a.appendChild(document.createTextNode(file));
            li2.appendChild(a);
            li2.appendChild(document.createTextNode(' '));
            addWopiLink(li2, doc['@unid'], file);
          } else if (file.endsWith('.xlsx')) {
            let a = document.createElement('a');
            a.href = `ms-excel:ofe|u|https://frascati.projectkeep.io/api/webdav-v1/attachment/demo/${doc['@unid']}/${file}`;
            a.appendChild(document.createTextNode(file));
            li2.appendChild(a);
            li2.appendChild(document.createTextNode(' '));
            addWopiLink(li2, doc['@unid'], file);
          } else if (file.endsWith('.pptx')) {
            let a = document.createElement('a');
            a.href = `ms-powerpoint:ofe|u|https://frascati.projectkeep.io/api/webdav-v1/attachment/demo/${doc['@unid']}/${file}`;
            a.appendChild(document.createTextNode(file));
            li2.appendChild(a);
            li2.appendChild(document.createTextNode(' '));
            addWopiLink(li2, doc['@unid'], file);
          } else {
            addWopiLink(li2, doc['@unid'], file);
          }
          ul.appendChild(li2);
        });
        if (ul.childNodes.length > 0) {
          li.appendChild(ul);
        }
        docList.appendChild(li);
      });
      statusMsg('Document lists loaded');
    })
    .catch((err) => {
      statusMsg('Failure: ' + err.message);
      console.error(err);
    })
    .finally(() => (document.body.style.cursor = 'default'));
};

const addWopiLink = (list, unid, fileName) => {
  list.appendChild(document.createElement('br'));
  const wopiLink = document.createElement('a');
  wopiLink.addEventListener('click', (e) => {
    e.preventDefault();
    launchWopi(unid, fileName);
  });
  wopiLink.href = '#';
  wopiLink.appendChild(document.createTextNode(`Collabera: ${fileName}`));
  list.appendChild(wopiLink);
};

const launchWopi = (unid, fileName) => {
  alert(`Launching WOPI for ${unid}/${fileName}`);
};

const bootstrap = () => {
  let login_button = document.getElementById('login-btn');
  login_button.addEventListener('click', formLogin);
};

if (document.readyState != 'loading') {
  bootstrap();
} else {
  document.addEventListener('DOMContentLoaded', bootstrap);
}
