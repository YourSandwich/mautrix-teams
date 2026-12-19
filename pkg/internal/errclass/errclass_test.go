// mautrix-teams - A Matrix-Microsoft Teams puppeting bridge.
// Copyright (C) 2026 Sandwich
//
// This program is free software: you can redistribute it and/or modify
// it under the terms of the GNU Affero General Public License as published by
// the Free Software Foundation, either version 3 of the License, or
// (at your option) any later version.
//
// This program is distributed in the hope that it will be useful,
// but WITHOUT ANY WARRANTY; without even the implied warranty of
// MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.  See the
// GNU Affero General Public License for more details.
//
// You should have received a copy of the GNU Affero General Public License
// along with this program.  If not, see <https://www.gnu.org/licenses/>.
package errclass

import (
	"context"
	"crypto/tls"
	"crypto/x509"
	"errors"
	"net"
	"net/url"
	"os"
	"syscall"
	"testing"
)

func TestWithoutURLNamesOnlyTheCauseClass(t *testing.T) {
	const host = "private-host-4e2b.example"
	addr := &net.TCPAddr{IP: net.IPv4(192, 0, 2, 7), Port: 443}
	lookup := func(failure net.DNSError) error {
		failure.Name, failure.Server = host, "192.0.2.53:53"
		return &net.OpError{Op: "dial", Net: "tcp", Err: &failure}
	}
	for want, cause := range map[string]error{
		"Get: dial tcp: connection refused": &net.OpError{Op: "dial", Net: "tcp", Addr: addr,
			Err: os.NewSyscallError("connect", syscall.ECONNREFUSED)},
		"Get: read tcp: i/o timeout":     &net.OpError{Op: "read", Net: "tcp", Addr: addr, Err: os.ErrDeadlineExceeded},
		"Get: dial tcp":                  &net.OpError{Op: "dial", Net: "tcp", Addr: addr},
		"Get: lookup: no such host":      lookup(net.DNSError{Err: "no such host", IsNotFound: true}),
		"Get: lookup: timeout":           lookup(net.DNSError{Err: "i/o timeout", IsTimeout: true}),
		"Get: lookup: temporary failure": lookup(net.DNSError{Err: "server misbehaving", IsTemporary: true}),
		"Get: lookup: failed":            lookup(net.DNSError{Err: "cannot unmarshal DNS message"}),
		"Get: dial tcp: address error": &net.OpError{Op: "dial", Net: "tcp",
			Err: &net.AddrError{Err: "missing port in address", Addr: host}},
		"Get: tls: certificate is not for this host": &tls.CertificateVerificationError{Err: x509.HostnameError{
			Certificate: &x509.Certificate{DNSNames: []string{"other-4e2b.example"}}, Host: host}},
		"Get: tls: certificate signed by an unknown authority": &tls.CertificateVerificationError{
			Err: x509.UnknownAuthorityError{}},
		"Get: tls: certificate invalid": &tls.CertificateVerificationError{Err: x509.CertificateInvalidError{
			Reason: x509.NameMismatch, Detail: host}},
		"Get: tls: certificate refused": &tls.CertificateVerificationError{Err: errors.New("x509: " + host)},
		"Get: context canceled":         context.Canceled,
		"Get: no cause":                 nil,
	} {
		whole := &url.Error{Op: "Get", URL: "https://" + host + "/private-path-4e2b", Err: cause}
		got := WithoutURL(whole)
		switch {
		case got.Error() != want:
			t.Errorf("WithoutURL(%v) = %q, want %q", whole, got, want)
		case !errors.Is(got, whole):
			t.Errorf("%s: the error does not unwrap to the original", want)
		}
	}
}

func TestWithoutURLLeavesOtherErrorsAsTheyAre(t *testing.T) {
	plain := errors.New("not a request")
	if got := WithoutURL(plain); got != plain {
		t.Errorf("WithoutURL(%v) = %v, want the same error", plain, got)
	}
}
