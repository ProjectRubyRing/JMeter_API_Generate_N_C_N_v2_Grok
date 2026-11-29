package org.apache.jmeter.services
// テスト用のスタブ: JMeter の FileServer（getBaseDir = JMX のフォルダ）。runner.groovy から perf 構成の Groovy を実行するときに使う
class FileServer {
    static FileServer getFileServer() { new FileServer() }
    String getBaseDir() { System.getProperty('jmx.basedir', '.') }
}
