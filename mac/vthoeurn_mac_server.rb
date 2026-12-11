#!/usr/bin/ruby
# V-thoeurn (Quick Format) — Zero-Dependency macOS Ruby Fallback Local HTTPS Server & Auto-Sync
# Uses ONLY macOS built-in /usr/bin/ruby (socket + openssl + json + curl) so it works on brand-new Macs without Xcode CLT.

require 'socket'
require 'openssl'
require 'json'
require 'fileutils'
require 'uri'

HOST = '127.0.0.1'
PORT = (ENV['VTHOEURN_PORT'] || '47821').to_i
BASE_DIR = ENV['VTHOEURN_HOME'] || File.join(Dir.home, 'Library', 'Application Support', 'VthoeurnQuickFormat')
WWW_DIR = File.join(BASE_DIR, 'www')
CERT_FILE = File.join(BASE_DIR, 'certs', 'localhost.crt')
KEY_FILE = File.join(BASE_DIR, 'certs', 'localhost.key')
STATE_FILE = File.join(WWW_DIR, '.sync_state.json')
REMOTE_BASE = 'https://venengchanthoeurn-a11y.github.io/vthoeurn-quick-format'

SYNC_FILES = %w[
  taskpane.html thesis_dialog.html taskpane.js taskpane.css icons.js lang.js
  chart_editor.js ooxml_tools.js math_omml.js visual_templates.js visual_catalog.js
  kbach_textures.js ume_logos.js khmer_templates.js ppt_mac.js
  assets/icon-16.png assets/icon-32.png assets/icon-80.png
]

MIME_MAP = {
  '.html' => 'text/html; charset=utf-8',
  '.js'   => 'application/javascript; charset=utf-8',
  '.css'  => 'text/css; charset=utf-8',
  '.json' => 'application/json; charset=utf-8',
  '.xml'  => 'application/xml; charset=utf-8',
  '.svg'  => 'image/svg+xml',
  '.png'  => 'image/png',
  '.jpg'  => 'image/jpeg',
  '.jpeg' => 'image/jpeg'
}

$sync_mutex = Mutex.new
$sync_status = { 'version' => 26, 'updatedAt' => '', 'online' => false, 'lastSyncOk' => false }

begin
  if File.file?(STATE_FILE)
    st = JSON.parse(File.read(STATE_FILE, encoding: 'UTF-8'))
    $sync_status['version'] = st['version'].to_i if st['version']
    $sync_status['updatedAt'] = st['updatedAt'].to_s if st['updatedAt']
  end
rescue StandardError
end

def curl_get(url, out_path, max_time = 12)
  system('/usr/bin/curl', '-fsSL', '--max-time', max_time.to_s, '-H', 'Cache-Control: no-cache', url, '-o', out_path)
end

def perform_sync(force = false)
  return { 'ok' => true, 'busy' => true, 'version' => $sync_status['version'] } unless $sync_mutex.try_lock
  begin
    ts = Time.now.to_i
    ver_tmp = File.join(BASE_DIR, ".ver_#{ts}.json")
    unless curl_get("#{REMOTE_BASE}/version.json?t=#{ts}", ver_tmp, 6) && File.file?(ver_tmp)
      FileUtils.rm_f(ver_tmp)
      $sync_status['online'] = false
      return { 'ok' => true, 'online' => false, 'updated' => false, 'version' => $sync_status['version'] }
    end
    meta = JSON.parse(File.read(ver_tmp, encoding: 'UTF-8').sub(/\A\uFEFF/, ''))
    FileUtils.rm_f(ver_tmp)
    $sync_status['online'] = true
    r_ver = (meta['version'] || $sync_status['version']).to_i
    r_upd = (meta['updatedAt'] || '').to_s

    if !force && !$sync_status['updatedAt'].empty? && r_upd == $sync_status['updatedAt'] && r_ver == $sync_status['version']
      $sync_status['lastSyncOk'] = true
      return { 'ok' => true, 'online' => true, 'updated' => false, 'version' => r_ver, 'updatedAt' => r_upd }
    end

    stage = File.join(BASE_DIR, ".stage_#{ts}")
    FileUtils.mkdir_p(stage)
    begin
      ok_all = true
      SYNC_FILES.each do |rel|
        dst = File.join(stage, rel)
        FileUtils.mkdir_p(File.dirname(dst))
        unless curl_get("#{REMOTE_BASE}/mac/#{rel}?t=#{ts}", dst, 18) && File.size?(dst).to_i >= 32
          ok_all = false
          break
        end
      end
      if ok_all
        SYNC_FILES.each do |rel|
          dst = File.join(WWW_DIR, rel)
          FileUtils.mkdir_p(File.dirname(dst))
          FileUtils.mv(File.join(stage, rel), dst)
        end
        $sync_status['version'] = r_ver
        $sync_status['updatedAt'] = r_upd
        $sync_status['lastSyncOk'] = true
        File.write(STATE_FILE, JSON.generate({ 'version' => r_ver, 'updatedAt' => r_upd, 'syncedAt' => Time.now.utc.iso8601 }))
        return { 'ok' => true, 'online' => true, 'updated' => true, 'version' => r_ver, 'updatedAt' => r_upd }
      end
    ensure
      FileUtils.rm_rf(stage)
    end
    { 'ok' => true, 'online' => true, 'updated' => false, 'version' => $sync_status['version'] }
  rescue StandardError => e
    { 'ok' => true, 'online' => $sync_status['online'], 'updated' => false, 'error' => e.message }
  ensure
    $sync_mutex.unlock
  end
end

Thread.new do
  sleep 3
  loop do
    perform_sync(false) rescue nil
    sleep 1800
  end
end

def send_resp(io, status, text, ctype, body, head_only = false)
  hdr = "HTTP/1.1 #{status} #{text}\r\n" \
        "Content-Type: #{ctype}\r\n" \
        "Content-Length: #{body.bytesize}\r\n" \
        "Cache-Control: no-store, no-cache, must-revalidate\r\n" \
        "Access-Control-Allow-Origin: *\r\n" \
        "Connection: close\r\n\r\n"
  io.write(hdr)
  io.write(body) unless head_only
end

ctx = OpenSSL::SSL::SSLContext.new
ctx.cert = OpenSSL::X509::Certificate.new(File.read(CERT_FILE))
ctx.key = OpenSSL::PKey::RSA.new(File.read(KEY_FILE))

tcp = TCPServer.new(HOST, PORT)
ssl_srv = OpenSSL::SSL::SSLServer.new(tcp, ctx)
www_real = File.realpath(WWW_DIR)

loop do
  begin
    client = ssl_srv.accept
    Thread.new(client) do |io|
      begin
        req_line = io.gets
        next unless req_line
        method, raw_path = req_line.strip.split(' ', 3)
        while (line = io.gets)
          break if line == "\r\n" || line == "\n"
        end
        head_only = (method == 'HEAD')
        path_only, query = (raw_path || '/').split('?', 2)
        path_only = URI.decode_www_form_component(path_only || '/')

        if path_only == '/api/health'
          body = JSON.generate($sync_status.merge('ok' => true, 'mode' => 'offline'))
          send_resp(io, 200, 'OK', 'application/json; charset=utf-8', body, head_only)
        elsif path_only == '/api/sync'
          force = (query || '').include?('force=1')
          body = JSON.generate(perform_sync(force))
          send_resp(io, 200, 'OK', 'application/json; charset=utf-8', body, head_only)
        else
          path_only = '/taskpane.html' if path_only == '/' || path_only.empty?
          rel = path_only.sub(%r{\A/+}, '')
          if rel.include?('..')
            send_resp(io, 403, 'Forbidden', 'text/plain', 'Forbidden', head_only)
            next
          end
          full = File.expand_path(File.join(www_real, rel))
          unless full.start_with?(www_real + '/')
            send_resp(io, 403, 'Forbidden', 'text/plain', 'Forbidden', head_only)
            next
          end
          if !File.file?(full)
            lc = rel.downcase
            if lc.start_with?('officejs/') && lc.end_with?('/office_strings.js')
              fb = File.join(www_real, 'officejs', 'en-us', 'office_strings.js')
              full = fb if File.file?(fb)
            elsif lc.start_with?('officejs/telemetry/') && lc.end_with?('.js')
              send_resp(io, 200, 'OK', 'application/javascript; charset=utf-8', "/* offline */\n", head_only)
              next
            end
          end
          if File.file?(full)
            ctype = MIME_MAP[File.extname(full).downcase] || 'application/octet-stream'
            send_resp(io, 200, 'OK', ctype, File.binread(full), head_only)
          else
            send_resp(io, 404, 'Not Found', 'text/plain', 'Not Found', head_only)
          end
        end
      rescue StandardError
      ensure
        io.close rescue nil
      end
    end
  rescue StandardError
  end
end
