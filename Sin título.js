function testFetchOdataRoot() {
  const login = getCredentialsCreatio();
  const url = "https://unisono.creatio.com/0/odata/";
  const res = fetchWithRetry({
    url: url,
    method: 'get',
    headers: {
      Cookie: login.cookie,
      BPMCSRF: login.csrf
    }
  });
  Logger.log(res.getContentText());
}
