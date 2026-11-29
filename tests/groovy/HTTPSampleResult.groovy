package org.apache.jmeter.protocol.http.sampler
// テスト用のスタブ: JMeter の HTTPSampleResult（HTTP リクエストの結果）。perf 構成のデバッグログ（D01）が使うメソッドだけを持つ。
//   body = JMeter が送ったリクエストボディ（getQueryString）/ code・message = 応答コード・応答メッセージ
//   assertions = 検証（アサーション）の結果（MockAssertion）
class HTTPSampleResult {
    String label = ''
    long start = 0L
    boolean ok = true
    String code = '200'
    String message = 'OK'
    String method = 'GET'
    String url = ''
    String body = ''
    String requestHeaders = ''
    List assertions = []
    String responseData = ''
    String getSampleLabel() { label }
    long getStartTime() { start }
    boolean isSuccessful() { ok }
    String getResponseCode() { code }
    String getResponseMessage() { message }
    String getHTTPMethod() { method }
    URL getURL() { url ? new URL(url) : null }
    String getUrlAsString() { url ? new URL(url).toExternalForm() : '' }
    String getQueryString() { body }
    String getRequestHeaders() { requestHeaders }
    Object[] getAssertionResults() { assertions as Object[] }
    String getResponseDataAsString() { responseData }
}

// テスト用のスタブ: JMeter の AssertionResult（検証の失敗・エラーとメッセージ）
class MockAssertion {
    boolean failure = false
    boolean error = false
    String failureMessage = ''
    boolean isFailure() { failure }
    boolean isError() { error }
    String getFailureMessage() { failureMessage }
}
