# -*- coding: utf-8 -*-
"""
認証付きプロキシ透過ローカルリレー (HTTP / HTTPS CONNECT / SOCKS5対応)
========================================================================
各アカウントの分離プロセス (isolated_pane_worker.py) に対して、
専用の 127.0.0.1:<port> ローカルプロキシを割り当て、上流プロキシへの
認証ヘッダ (Proxy-Authorization) や SOCKS5 ユーザー名/パスワード認証を
透過処理します。これにより Chromium の認証ポップアップを完全に防ぎます。
"""
import base64
import select
import socket
import struct
import threading
from typing import Optional

from .account_bridge import ProxyConfig


class LocalAuthProxyRelay:
    """ペイン(アカウント)専用のローカルHTTPプロキシリレー"""

    def __init__(self, upstream: ProxyConfig):
        self.upstream = upstream
        self._server_sock: Optional[socket.socket] = None
        self._accept_thread: Optional[threading.Thread] = None
        self._running = False
        self.local_port: int = 0

        self._http_auth_header = ""
        if upstream.username:
            token = base64.b64encode(
                f"{upstream.username}:{upstream.password}".encode("utf-8")
            ).decode("ascii")
            self._http_auth_header = f"Proxy-Authorization: Basic {token}\r\n"

    def start(self) -> int:
        self._server_sock = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
        self._server_sock.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
        self._server_sock.bind(("127.0.0.1", 0))
        self.local_port = int(self._server_sock.getsockname()[1])
        self._server_sock.listen(128)
        self._server_sock.settimeout(1.0)
        self._running = True
        self._accept_thread = threading.Thread(
            target=self._accept_loop, name=f"ProxyRelay-{self.local_port}", daemon=True
        )
        self._accept_thread.start()
        return self.local_port

    def stop(self) -> None:
        self._running = False
        if self._server_sock:
            try:
                self._server_sock.close()
            except Exception:
                pass
            self._server_sock = None

    def _accept_loop(self) -> None:
        assert self._server_sock is not None
        while self._running:
            try:
                client, _ = self._server_sock.accept()
                threading.Thread(
                    target=self._handle_client, args=(client,), daemon=True
                ).start()
            except socket.timeout:
                continue
            except OSError:
                break
            except Exception:
                continue

    def _handle_client(self, client: socket.socket) -> None:
        upstream_sock: Optional[socket.socket] = None
        try:
            client.settimeout(20.0)
            req = b""
            while b"\r\n\r\n" not in req and len(req) < 65536:
                chunk = client.recv(4096)
                if not chunk:
                    return
                req += chunk

            head, sep, rest = req.partition(b"\r\n\r\n")
            if not sep:
                return

            lines = head.decode("latin-1", errors="ignore").split("\r\n")
            if not lines:
                return
            request_line = lines[0]
            parts = request_line.split()
            if len(parts) < 2:
                return
            method, target = parts[0].upper(), parts[1]

            scheme = self.upstream.scheme.lower()
            if scheme.startswith("socks5"):
                upstream_sock = self._connect_via_socks5(method, target, lines, rest, client)
            else:
                upstream_sock = self._connect_via_http_proxy(lines, rest)

            if upstream_sock is None:
                return

            self._pipe_bidirectional(client, upstream_sock)
        except Exception:
            try:
                client.sendall(b"HTTP/1.1 502 Bad Gateway\r\nConnection: close\r\n\r\n")
            except Exception:
                pass
        finally:
            for s in (client, upstream_sock):
                if s:
                    try:
                        s.close()
                    except Exception:
                        pass

    def _connect_via_http_proxy(self, lines: list[str], rest: bytes) -> socket.socket:
        filtered = [
            ln for ln in lines[1:]
            if not ln.lower().startswith("proxy-authorization:")
        ]
        rebuilt = (
            lines[0]
            + "\r\n"
            + "\r\n".join(filtered)
            + "\r\n"
            + self._http_auth_header
            + "\r\n"
        )
        upstream_sock = socket.create_connection(
            (self.upstream.host, self.upstream.port), timeout=20.0
        )
        upstream_sock.sendall(rebuilt.encode("latin-1") + rest)
        return upstream_sock

    def _connect_via_socks5(
        self,
        method: str,
        target: str,
        lines: list[str],
        rest: bytes,
        client: socket.socket,
    ) -> Optional[socket.socket]:
        """ローカルHTTP(CONNECT/通常HTTP)要求を認証付き上流SOCKS5プロキシへ変換転送"""
        if method == "CONNECT":
            host, _, port_str = target.rpartition(":")
            dst_host = host.strip("[]")
            dst_port = int(port_str or 443)
        else:
            from urllib.parse import urlparse
            u = urlparse(target)
            dst_host = u.hostname or ""
            dst_port = int(u.port or (443 if u.scheme == "https" else 80))

        if not dst_host:
            return None

        sock = socket.create_connection(
            (self.upstream.host, self.upstream.port), timeout=20.0
        )

        # 1. SOCKS5 ハンドシェイク
        use_auth = bool(self.upstream.username)
        methods = b"\x00\x02" if use_auth else b"\x00"
        sock.sendall(b"\x05" + bytes([len(methods)]) + methods)
        resp = self._recv_exact(sock, 2)
        if len(resp) < 2 or resp[0] != 5:
            sock.close()
            return None

        chosen = resp[1]
        if chosen == 0x02:
            u_bytes = self.upstream.username.encode("utf-8")
            p_bytes = self.upstream.password.encode("utf-8")
            sock.sendall(b"\x01" + bytes([len(u_bytes)]) + u_bytes + bytes([len(p_bytes)]) + p_bytes)
            auth_resp = self._recv_exact(sock, 2)
            if len(auth_resp) < 2 or auth_resp[1] != 0x00:
                sock.close()
                return None
        elif chosen != 0x00:
            sock.close()
            return None

        # 2. CONNECT コマンド (DOMAINNAME)
        host_b = dst_host.encode("utf-8")
        req_pkt = b"\x05\x01\x00\x03" + bytes([len(host_b)]) + host_b + struct.pack("!H", dst_port)
        sock.sendall(req_pkt)

        hdr = self._recv_exact(sock, 4)
        if len(hdr) < 4 or hdr[1] != 0x00:
            sock.close()
            return None
        atyp = hdr[3]
        if atyp == 1:
            self._recv_exact(sock, 4 + 2)
        elif atyp == 3:
            alen = self._recv_exact(sock, 1)[0]
            self._recv_exact(sock, alen + 2)
        elif atyp == 4:
            self._recv_exact(sock, 16 + 2)

        if method == "CONNECT":
            client.sendall(b"HTTP/1.1 200 Connection Established\r\n\r\n")
            if rest:
                sock.sendall(rest)
        else:
            from urllib.parse import urlparse
            u = urlparse(target)
            path = (u.path or "/") + (f"?{u.query}" if u.query else "")
            req_ver = lines[0].split()[-1] if len(lines[0].split()) >= 3 else "HTTP/1.1"
            filtered = [
                ln for ln in lines[1:]
                if not ln.lower().startswith(("proxy-connection:", "proxy-authorization:"))
            ]
            rebuilt = f"{method} {path} {req_ver}\r\n" + "\r\n".join(filtered) + "\r\n\r\n"
            sock.sendall(rebuilt.encode("latin-1") + rest)

        return sock

    @staticmethod
    def _recv_exact(sock: socket.socket, n: int) -> bytes:
        buf = b""
        while len(buf) < n:
            chunk = sock.recv(n - len(buf))
            if not chunk:
                break
            buf += chunk
        return buf

    def _pipe_bidirectional(self, client: socket.socket, upstream: socket.socket) -> None:
        client.settimeout(None)
        upstream.settimeout(None)
        sockets = [client, upstream]
        while self._running:
            rlist, _, elist = select.select(sockets, [], sockets, 60.0)
            if elist or not rlist:
                break
            for s in rlist:
                data = s.recv(32768)
                if not data:
                    return
                dst = upstream if s is client else client
                dst.sendall(data)
