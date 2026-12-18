// mautrix-teams - A Matrix-Microsoft Teams puppeting bridge.
// Copyright (C) 2024 Tulir Asokan (mautrix-slack)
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
package connector

import (
	"context"
	"errors"
	"fmt"
	"net/http"
	"strings"
	"time"

	"go.mau.fi/util/l10n"
	"maunium.net/go/mautrix/bridgev2"
	"maunium.net/go/mautrix/bridgev2/database"
	"maunium.net/go/mautrix/bridgev2/networkid"

	"go.mau.fi/mautrix-teams/pkg/msteams"
	"go.mau.fi/mautrix-teams/pkg/teamsid"
)

const (
	LoginFlowIDDeviceCode         = "device_code"
	LoginFlowIDDeviceCodeTenant   = "device_code_tenant"
	LoginFlowIDDeviceCodePersonal = "device_code_personal"
	LoginFlowIDAuthCode           = "auth_code"
	LoginFlowIDAuthCodePersonal   = "auth_code_personal"
	LoginStepIDTenantPrompt       = "fi.mau.teams.login.tenant"
	LoginStepIDDeviceCodePrompt   = "fi.mau.teams.login.device_code"
	LoginStepIDAuthCodePrompt     = "fi.mau.teams.login.auth_code"
	LoginStepIDComplete           = "fi.mau.teams.login.complete"
)

func (tc *TeamsConnector) GetLoginFlows() []bridgev2.LoginFlow {
	return []bridgev2.LoginFlow{
		{
			Name:        l10n.Unlocalized("Work or school account"),
			Description: l10n.Unlocalized("Log in with a work or school Microsoft account through Microsoft's device-code flow. Picks your default organisation when you have several."),
			ID:          LoginFlowIDDeviceCode,
		},
		{
			Name:        l10n.Unlocalized("Work or school account (specific organisation)"),
			Description: l10n.Unlocalized("Like the work flow, but asks for a tenant GUID (or domain) first. Use this when you belong to several organisations and want to bridge one that isn't your default."),
			ID:          LoginFlowIDDeviceCodeTenant,
		},
		{
			Name:        l10n.Unlocalized("Personal Microsoft account"),
			Description: l10n.Unlocalized("Log in with a personal account (Outlook.com, Hotmail, Live) as used by Teams free. Microsoft signs these in through a different app, so pick this flow for them."),
			ID:          LoginFlowIDDeviceCodePersonal,
		},
		{
			Name:        l10n.Unlocalized("Work or school account (browser sign-in)"),
			Description: l10n.Unlocalized("Like the work or school flow, but signs in interactively in your browser instead of through a device code. Use this when the organisation blocks device-code logins."),
			ID:          LoginFlowIDAuthCode,
		},
		{
			Name:        l10n.Unlocalized("Personal Microsoft account (browser sign-in)"),
			Description: l10n.Unlocalized("Like the personal flow, but signs in interactively in your browser instead of through a device code."),
			ID:          LoginFlowIDAuthCodePersonal,
		},
	}
}

func (tc *TeamsConnector) CreateLogin(ctx context.Context, user *bridgev2.User, flowID string) (bridgev2.LoginProcess, error) {
	switch flowID {
	case LoginFlowIDDeviceCode:
		return &TeamsDeviceCodeLogin{connector: tc, User: user, tenant: "common"}, nil
	case LoginFlowIDDeviceCodeTenant:
		return &TeamsDeviceCodeLogin{connector: tc, User: user, askForTenant: true}, nil
	case LoginFlowIDDeviceCodePersonal:
		return &TeamsDeviceCodeLogin{connector: tc, User: user, personal: true}, nil
	case LoginFlowIDAuthCode:
		return &TeamsAuthCodeLogin{connector: tc, User: user, personal: false}, nil
	case LoginFlowIDAuthCodePersonal:
		return &TeamsAuthCodeLogin{connector: tc, User: user, personal: true}, nil
	}
	return nil, fmt.Errorf("unknown login flow %q", flowID)
}

type TeamsDeviceCodeLogin struct {
	connector *TeamsConnector
	User      *bridgev2.User

	tenant       string // resolved tenant alias or GUID used for device-code endpoint
	askForTenant bool   // true when the flow prompts the user for a tenant first
	personal     bool

	deviceCode string
	interval   time.Duration
	expiresAt  time.Time
}

var (
	_ bridgev2.LoginProcessDisplayAndWait = (*TeamsDeviceCodeLogin)(nil)
	_ bridgev2.LoginProcessUserInput      = (*TeamsDeviceCodeLogin)(nil)
)

func (l *TeamsDeviceCodeLogin) Start(ctx context.Context) (*bridgev2.LoginStep, error) {
	if l.askForTenant {
		return &bridgev2.LoginStep{
			Type:         bridgev2.LoginStepTypeUserInput,
			StepID:       LoginStepIDTenantPrompt,
			Instructions: l10n.Unlocalized("Enter the Azure tenant GUID or verified domain (e.g. `contoso.onmicrosoft.com`) you want to sign into. Leave empty to fall back to your default tenant."),
			UserInputParams: &bridgev2.LoginUserInputParams{
				Fields: []bridgev2.LoginInputDataField{{
					Type:        bridgev2.LoginInputFieldTypeUsername,
					ID:          "tenant",
					Name:        l10n.Unlocalized("Tenant"),
					Description: l10n.Unlocalized("Leave empty for `common`."),
				}},
			},
		}, nil
	}
	return l.startDeviceCode(ctx)
}

func (l *TeamsDeviceCodeLogin) SubmitUserInput(ctx context.Context, input map[string]string) (*bridgev2.LoginStep, error) {
	tenant := strings.TrimSpace(input["tenant"])
	if tenant == "" {
		tenant = "common"
	}
	l.tenant = tenant
	l.askForTenant = false
	return l.startDeviceCode(ctx)
}

func (l *TeamsDeviceCodeLogin) startDeviceCode(ctx context.Context) (*bridgev2.LoginStep, error) {
	tenant := l.tenant
	if tenant == "" {
		tenant = "common"
	}
	// "common" accepts both AAD work/school accounts and Microsoft
	// Accounts (consumer). We route tenant-specific behaviour downstream
	// based on the id_token's tid claim.
	resp, err := msteams.StartDeviceCode(ctx, http.DefaultClient, tenant, l.personal)
	if err != nil {
		return nil, fmt.Errorf("request device code: %w", err)
	}
	l.deviceCode = resp.DeviceCode
	l.interval = time.Duration(resp.Interval) * time.Second
	l.expiresAt = time.Now().Add(time.Duration(resp.ExpiresIn) * time.Second)

	// Instructions intentionally omit the code itself - the framework renders
	// DisplayAndWaitParams.Data as a separate <code> block right after the
	// instructions, so embedding the code here would duplicate it.
	instr := fmt.Sprintf(
		"Open %s in a browser and enter the code below.\n\nAfter you approve the login, this step will complete automatically. The code expires in %d minutes.",
		resp.VerificationURI, resp.ExpiresIn/60,
	)
	return &bridgev2.LoginStep{
		Type:         bridgev2.LoginStepTypeDisplayAndWait,
		StepID:       LoginStepIDDeviceCodePrompt,
		Instructions: l10n.Unlocalized(instr),
		DisplayAndWaitParams: &bridgev2.LoginDisplayAndWaitParams{
			Type: bridgev2.LoginDisplayTypeCode,
			Data: resp.UserCode,
		},
	}, nil
}

func (l *TeamsDeviceCodeLogin) Cancel() {}

func (l *TeamsDeviceCodeLogin) Wait(ctx context.Context) (*bridgev2.LoginStep, error) {
	if l.deviceCode == "" {
		return nil, fmt.Errorf("device code login not started")
	}
	pollTenant := l.tenant
	if pollTenant == "" {
		pollTenant = "common"
	}
	tok, err := msteams.PollDeviceCode(ctx, http.DefaultClient, pollTenant, l.personal, l.deviceCode, l.interval)
	if err != nil {
		return nil, fmt.Errorf("poll device code: %w", err)
	}
	return completeTeamsLogin(ctx, l.User, l.personal, tok)
}

// completeTeamsLogin turns the OAuth tokens of either sign-in flow into a connected user login.
func completeTeamsLogin(ctx context.Context, user *bridgev2.User, personal bool, tok *msteams.DeviceCodeToken) (*bridgev2.LoginStep, error) {
	claims, err := msteams.ParseIDToken(tok.IDToken)
	if err != nil {
		return nil, fmt.Errorf("parse id_token: %w", err)
	}
	if claims.TenantID == "" || claims.ObjectID == "" {
		return nil, fmt.Errorf("id_token missing tid/oid claims")
	}
	mri := ""
	if !personal {
		mri = workMRI(claims.ObjectID)
	}

	client, err := msteams.NewClient(msteams.ClientConfig{
		Personal:     personal,
		TenantID:     claims.TenantID,
		UserMRI:      mri,
		AuthToken:    tok.AccessToken,
		RefreshToken: tok.RefreshToken,
		Logger:       user.Log,
	})
	if err != nil {
		return nil, fmt.Errorf("construct client: %w", err)
	}
	if err := client.RefreshSkypeToken(ctx); err != nil {
		_ = client.Close()
		return nil, fmt.Errorf("exchange skype token: %w", err)
	}
	_, skype := client.SnapshotTokens()
	chatSvc := client.ChatSvcBase()
	skypeID := client.SkypeID()
	_ = client.Close()
	if skype == nil || skype.Value == "" {
		return nil, fmt.Errorf("authz returned no skype token")
	}
	if personal {
		if mri, err = personalMRI(skypeID); err != nil {
			return nil, err
		}
	}
	remoteName := mri
	for _, c := range []string{claims.DisplayName, claims.UPN, claims.PreferredUN, claims.Email} {
		if c != "" {
			remoteName = c
			break
		}
	}

	ul, err := user.NewLogin(ctx, &database.UserLogin{
		ID:         teamsid.MakeUserLoginID(mri),
		RemoteName: remoteName,
		Metadata: &UserLoginMetadata{
			TenantID:     claims.TenantID,
			UserMRI:      mri,
			DisplayName:  claims.DisplayName,
			SkypeToken:   skype.Value,
			AuthToken:    tok.AccessToken,
			RefreshToken: tok.RefreshToken,
			ChatSvcBase:  chatSvc,
		},
	}, &bridgev2.NewLoginParams{
		DeleteOnConflict: true,
	})
	if err != nil {
		return nil, err
	}
	// The bridgev2 framework does not auto-connect new logins after
	// NewLogin returns; Connect only runs on bridge start or reset. Fire it
	// here in the background so the user's chats start syncing immediately.
	go ul.Client.Connect(ul.Log.WithContext(context.Background()))
	return &bridgev2.LoginStep{
		Type:         bridgev2.LoginStepTypeComplete,
		StepID:       LoginStepIDComplete,
		Instructions: l10n.Unlocalized(fmt.Sprintf("Successfully logged into Teams as %s", remoteName)),
		CompleteParams: &bridgev2.LoginCompleteParams{
			UserLoginID: ul.ID,
			UserLogin:   ul,
		},
	}, nil
}

// workMRI and personalMRI build a login's ID; accountKind reads the kind back from it.
func workMRI(objectID string) string {
	return "8:orgid:" + objectID
}

// personalMRI refuses a Skype ID that accountKind would read as a work login's.
func personalMRI(skypeID string) (string, error) {
	switch {
	case skypeID == "":
		return "", fmt.Errorf("authz named no skype id for the personal account")
	case strings.HasPrefix(skypeID, "orgid:"):
		return "", fmt.Errorf("authz named a work account's id for the personal account")
	}
	return "8:" + skypeID, nil
}

// accountKind is the inverse of workMRI and personalMRI: only work login IDs start with "8:orgid:".
func accountKind(id networkid.UserLoginID) string {
	if strings.HasPrefix(string(id), "8:orgid:") {
		return "work"
	}
	return "personal"
}

// TeamsAuthCodeLogin signs in through the browser, for tenants that block the device-code grant.
type TeamsAuthCodeLogin struct {
	connector *TeamsConnector
	User      *bridgev2.User
	personal  bool

	verifier string
	state    string
}

var _ bridgev2.LoginProcessUserInput = (*TeamsAuthCodeLogin)(nil)

func (l *TeamsAuthCodeLogin) Start(ctx context.Context) (*bridgev2.LoginStep, error) {
	verifier, err := msteams.RandomURLToken()
	if err != nil {
		return nil, fmt.Errorf("generate PKCE verifier: %w", err)
	}
	state, err := msteams.RandomURLToken()
	if err != nil {
		return nil, fmt.Errorf("generate sign-in state: %w", err)
	}
	l.verifier, l.state = verifier, state
	loginURL := msteams.AuthCodeURL("", l.personal, verifier, state)
	return &bridgev2.LoginStep{
		Type:   bridgev2.LoginStepTypeUserInput,
		StepID: LoginStepIDAuthCodePrompt,
		Instructions: l10n.Unlocalized(fmt.Sprintf(
			"Open %s in a browser, sign in with your Microsoft account, and when the browser lands on a blank page afterwards, copy the full URL from the address bar and paste it here.",
			loginURL,
		)),
		UserInputParams: &bridgev2.LoginUserInputParams{
			Fields: []bridgev2.LoginInputDataField{{
				Type:        bridgev2.LoginInputFieldTypeToken,
				ID:          "redirect_url",
				Name:        l10n.Unlocalized("Redirect URL"),
				Description: l10n.Unlocalized("The address-bar URL after signing in (starts with https://login.microsoftonline.com/common/oauth2/nativeclient)"),
			}},
		},
	}, nil
}

func (l *TeamsAuthCodeLogin) SubmitUserInput(ctx context.Context, input map[string]string) (*bridgev2.LoginStep, error) {
	code, err := msteams.CodeFromRedirect(input["redirect_url"], l.state)
	if err != nil {
		l.logFailure("redirect", err)
		return nil, l.pasteRefused(err)
	}
	tok, err := msteams.ExchangeAuthCode(ctx, http.DefaultClient, "", l.personal, code, l.verifier)
	if err != nil {
		l.logFailure("exchange", err)
		return nil, fmt.Errorf("exchange auth code: %w", err)
	}
	step, err := completeTeamsLogin(ctx, l.User, l.personal, tok)
	if err != nil {
		l.logFailure("complete", err)
		return nil, err
	}
	l.User.Log.Info().Bool("personal", l.personal).Msg("Browser sign-in completed")
	return step, nil
}

// logFailure names a failed browser sign-in by its step, the paste's refusal reason and Microsoft's error; the paste and
// its text stay out.
func (l *TeamsAuthCodeLogin) logFailure(step string, err error) {
	ev := l.User.Log.Warn().Str("step", step)
	var pasted *msteams.PasteRefusedError
	if errors.As(err, &pasted) {
		ev = ev.Str("reason", pasted.Reason)
	}
	var refused *msteams.SignInRefusedError
	if errors.As(err, &refused) {
		ev = ev.Str("ms_error", refused.Name).Str("aadsts", refused.Code)
	}
	ev.Msg("Browser sign-in failed")
}

// pasteRefused says how to start over: bridgev2 drops a login attempt whose input failed.
func (l *TeamsAuthCodeLogin) pasteRefused(err error) error {
	flow := LoginFlowIDAuthCode
	if l.personal {
		flow = LoginFlowIDAuthCodePersonal
	}
	return fmt.Errorf("%w. This sign-in attempt has ended: send `login %s` to start a new one, then paste the address that starts with `%s`",
		err, flow, msteams.AuthCodeRedirectStart)
}

func (l *TeamsAuthCodeLogin) Cancel() {}
