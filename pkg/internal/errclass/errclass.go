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

// Package errclass names a failed request by its class for logs above debug: without its URL, and without the address
// or host name a dial or lookup writes. The whole error stays wrapped for errors.Is and errors.As and belongs on a
// debug line beside it.
package errclass

import (
	"errors"
	"net"
	"net/url"
	"os"
)

// New is an error whose text is the class text; Unwrap gives cause.
func New(text string, cause error) error {
	return &classError{text: text, cause: cause}
}

type classError struct {
	text  string
	cause error
}

func (e *classError) Error() string { return e.text }

func (e *classError) Unwrap() error { return e.cause }

// WithoutURL is a request's transport error without the address *url.Error writes into its text and without the
// address or host name of a dial or lookup inside it; an error holding no *url.Error comes back as it is.
func WithoutURL(err error) error {
	var ue *url.Error
	if !errors.As(err, &ue) {
		return err
	}
	return New(ue.Op+": "+causeClass(ue.Err), err)
}

// causeClass names a transport failure without the address or host name a dial or lookup error writes.
func causeClass(err error) string {
	if err == nil {
		return "no cause"
	}
	var dnsErr *net.DNSError
	if errors.As(err, &dnsErr) {
		switch {
		case dnsErr.IsNotFound:
			return "lookup: no such host"
		case dnsErr.IsTimeout:
			return "lookup: timeout"
		case dnsErr.IsTemporary:
			return "lookup: temporary failure"
		}
		return "lookup: failed"
	}
	var opErr *net.OpError
	if !errors.As(err, &opErr) {
		return err.Error()
	}
	text := opErr.Op + " " + opErr.Net
	var sysErr *os.SyscallError
	switch {
	case errors.As(opErr.Err, &sysErr) && sysErr.Err != nil:
		return text + ": " + sysErr.Err.Error()
	case opErr.Err != nil:
		return text + ": " + opErr.Err.Error()
	}
	return text
}
