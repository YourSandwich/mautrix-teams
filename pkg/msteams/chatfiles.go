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
package msteams

import (
	"bytes"
	"context"
	"encoding/json"
	"errors"
	"fmt"
	"io"
	"net/http"
	"net/url"
	"path"
	"strings"
)

const chatFilesFolder = "Microsoft Teams Chat Files"

// ChatFile is a file posted as a file card: in the sender's OneDrive, shared
// with a chat's members, or in a channel's folder of its team's SharePoint site.
type ChatFile struct {
	Name     string
	WebURL   string
	SiteURL  string
	SiteID   string
	UniqueID string
	ShareURL string
	ShareID  string
	// InChannel is set for files in a channel's folder, which every channel
	// member can open without a share of their own.
	InChannel bool
}

// UploadChatFile stores a file in the user's OneDrive and grants the other
// chat members read access, the way Teams does before posting a file card.
func (c *Client) UploadChatFile(ctx context.Context, threadID, name string, data []byte) (*ChatFile, error) {
	recipients, err := c.chatMemberObjectIDs(ctx, threadID)
	if err != nil {
		return nil, fmt.Errorf("list chat members: %w", err)
	}
	site, err := c.mySite(ctx)
	if err != nil {
		return nil, fmt.Errorf("find onedrive: %w", err)
	}
	siteURL, err := url.Parse(site)
	if err != nil {
		return nil, err
	}
	token, err := c.freshSharePointToken(ctx, siteURL.Host)
	if err != nil {
		return nil, fmt.Errorf("sharepoint token: %w", err)
	}

	var item struct {
		Name          string `json:"name"`
		WebURL        string `json:"webUrl"`
		SharepointIDs struct {
			ListItemUniqueID string `json:"listItemUniqueId"`
			SiteID           string `json:"siteId"`
		} `json:"sharepointIds"`
	}
	uploadURL := site + "/_api/v2.0/drive/root:/" + url.PathEscape(chatFilesFolder) + "/" + url.PathEscape(oneDriveName(name)) +
		":/content?@name.conflictBehavior=rename&$select=*,sharepointIds,webDavUrl"
	if err := c.bearerJSON(ctx, "PUT", uploadURL, token, bytes.NewReader(data), "application/octet-stream", &item); err != nil {
		return nil, fmt.Errorf("upload: %w", err)
	}
	file := &ChatFile{
		Name:     item.Name,
		WebURL:   item.WebURL,
		SiteURL:  site + "/",
		SiteID:   item.SharepointIDs.SiteID,
		UniqueID: item.SharepointIDs.ListItemUniqueID,
	}
	if len(recipients) == 0 {
		return file, nil
	}

	type recipient struct {
		ObjectID string `json:"objectId"`
	}
	// Members sign in to open the file and hear of it from the message, not
	// by mail. Without the Prefer header below SharePoint refuses both flags
	// false, their default; send them anyway so the request stands on its own.
	invite := struct {
		Recipients     []recipient `json:"recipients"`
		Roles          []string    `json:"roles"`
		RequireSignIn  bool        `json:"requireSignIn"`
		SendInvitation bool        `json:"sendInvitation"`
	}{Roles: []string{"read"}, RequireSignIn: true}
	for _, oid := range recipients {
		invite.Recipients = append(invite.Recipients, recipient{oid})
	}
	body, err := json.Marshal(invite)
	if err != nil {
		return nil, err
	}
	type sharingLink struct {
		WebURL string `json:"webUrl"`
	}
	var granted struct {
		Value []struct {
			ID       string      `json:"id"`
			Link     sharingLink `json:"link"`
			MainLink sharingLink `json:"mainLink"`
		} `json:"value"`
	}
	inviteURL := site + "/_api/v2.0/sites/root/items/" + file.UniqueID + "/driveItem/invite"
	req, err := c.bearerRequest(ctx, "POST", inviteURL, token, bytes.NewReader(body), "application/json")
	if err != nil {
		return nil, err
	}
	// As the web client asks. SharePoint then accepts the invite without the
	// flags and returns the sharing link for the file card.
	req.Header.Set("Prefer", "ReturnSpecificErrorCode,getDefaultLink")
	if err := c.doBearerJSON(req, &granted); err != nil {
		return nil, fmt.Errorf("share: %w", err)
	}
	if len(granted.Value) == 0 {
		return nil, errors.New("share: no permission granted")
	}
	perm := granted.Value[0]
	file.ShareID = perm.ID
	file.ShareURL = firstNonEmpty(perm.Link.WebURL, perm.MainLink.WebURL)
	return file, nil
}

// UploadChannelFile stores a file in a channel's folder of its team's
// SharePoint site, as Teams does before posting a file card to a channel.
// The channel's members can already read the folder, so nothing is shared.
func (c *Client) UploadChannelFile(ctx context.Context, groupID, channelID, name string, data []byte) (*ChatFile, error) {
	if groupID == "" {
		return nil, errors.New("the channel's team has no group id")
	}
	token, err := c.scopedToken(ctx, &c.graphAuth, c.RefreshGraphToken)
	if err != nil {
		return nil, fmt.Errorf("graph token: %w", err)
	}
	graph := firstNonEmpty(c.graphURLForTest, graphBaseURL)
	var folder struct {
		ID              string `json:"id"`
		ParentReference struct {
			DriveID string `json:"driveId"`
		} `json:"parentReference"`
	}
	folderURL := graph + "/teams/" + url.PathEscape(groupID) + "/channels/" + url.PathEscape(channelID) + "/filesFolder"
	if err := c.bearerJSON(ctx, "GET", folderURL, token, nil, "", &folder); err != nil {
		return nil, fmt.Errorf("find the channel's folder: %w", err)
	}
	if folder.ID == "" || folder.ParentReference.DriveID == "" {
		return nil, errors.New("find the channel's folder: no folder or drive id")
	}
	items := graph + "/drives/" + url.PathEscape(folder.ParentReference.DriveID) + "/items/"
	var uploaded struct {
		ID string `json:"id"`
	}
	uploadURL := items + url.PathEscape(folder.ID) + ":/" + url.PathEscape(oneDriveName(name)) +
		":/content?@microsoft.graph.conflictBehavior=rename"
	if err := c.bearerJSON(ctx, "PUT", uploadURL, token, bytes.NewReader(data), "application/octet-stream", &uploaded); err != nil {
		return nil, fmt.Errorf("upload: %w", err)
	}
	// Graph leaves sharepointIds out of the upload's answer unless selected.
	var item struct {
		Name          string `json:"name"`
		WebURL        string `json:"webUrl"`
		SharepointIDs struct {
			ListItemUniqueID string `json:"listItemUniqueId"`
			SiteID           string `json:"siteId"`
			SiteURL          string `json:"siteUrl"`
		} `json:"sharepointIds"`
	}
	if err := c.bearerJSON(ctx, "GET", items+url.PathEscape(uploaded.ID)+"?$select=name,webUrl,sharepointIds", token, nil, "", &item); err != nil {
		return nil, fmt.Errorf("read the uploaded file: %w", err)
	}
	return &ChatFile{
		Name:      item.Name,
		WebURL:    item.WebURL,
		SiteURL:   item.SharepointIDs.SiteURL,
		SiteID:    item.SharepointIDs.SiteID,
		UniqueID:  item.SharepointIDs.ListItemUniqueID,
		InChannel: true,
	}, nil
}

func (c *Client) chatMemberObjectIDs(ctx context.Context, threadID string) ([]string, error) {
	members := peersFromThreadID(threadID)
	if len(members) == 0 {
		chat, err := c.GetChat(ctx, threadID)
		if err != nil {
			return nil, err
		}
		for _, m := range chat.Members {
			members = append(members, m.MRI)
		}
	}
	var oids []string
	for _, mri := range members {
		if oid, ok := strings.CutPrefix(mri, "8:orgid:"); ok && mri != c.cfg.UserMRI {
			oids = append(oids, oid)
		}
	}
	return oids, nil
}

func (c *Client) mySite(ctx context.Context) (string, error) {
	c.tokenLock.RLock()
	site := c.mySiteURL
	c.tokenLock.RUnlock()
	if site != "" {
		return site, nil
	}
	token, err := c.scopedToken(ctx, &c.graphAuth, c.RefreshGraphToken)
	if err != nil {
		return "", fmt.Errorf("graph token: %w", err)
	}
	var me struct {
		MySite string `json:"mySite"`
	}
	if err := c.bearerJSON(ctx, "GET", firstNonEmpty(c.graphURLForTest, graphBaseURL)+"/me?$select=mySite", token, nil, "", &me); err != nil {
		return "", err
	}
	if me.MySite == "" {
		return "", errors.New("account has no onedrive site")
	}
	site = strings.TrimSuffix(me.MySite, "/")
	c.tokenLock.Lock()
	c.mySiteURL = site
	c.tokenLock.Unlock()
	return site, nil
}

func (c *Client) bearerJSON(ctx context.Context, method, endpoint, token string, body io.Reader, contentType string, out any) error {
	req, err := c.bearerRequest(ctx, method, endpoint, token, body, contentType)
	if err != nil {
		return err
	}
	return c.doBearerJSON(req, out)
}

func (c *Client) bearerRequest(ctx context.Context, method, endpoint, token string, body io.Reader, contentType string) (*http.Request, error) {
	req, err := http.NewRequestWithContext(ctx, method, endpoint, body)
	if err != nil {
		return nil, err
	}
	req.Header.Set("Authorization", "Bearer "+token)
	req.Header.Set("Accept", "application/json")
	if contentType != "" {
		req.Header.Set("Content-Type", contentType)
	}
	return req, nil
}

func (c *Client) doBearerJSON(req *http.Request, out any) error {
	resp, err := c.http.Do(req)
	if err != nil {
		return err
	}
	defer resp.Body.Close()
	if resp.StatusCode >= 400 {
		data, _ := io.ReadAll(io.LimitReader(resp.Body, 4096))
		if resp.StatusCode == http.StatusForbidden {
			return fmt.Errorf("%w: %s %s: %s", ErrForbidden, req.Method, req.URL.Path, data)
		}
		return fmt.Errorf("%s %s: %d %s", req.Method, req.URL.Path, resp.StatusCode, data)
	}
	if out == nil {
		return nil
	}
	return json.NewDecoder(resp.Body).Decode(out)
}

// OneDrive rejects these characters in file names.
func oneDriveName(name string) string {
	name = strings.Map(func(r rune) rune {
		if strings.ContainsRune(`"*:<>?/\|`, r) {
			return '_'
		}
		return r
	}, name)
	return strings.TrimSpace(name)
}

// fileCardsJSON builds properties.files the way the Teams web client posts it.
func fileCardsJSON(files []ChatFile) string {
	cards := make([]map[string]any, len(files))
	for i, f := range files {
		ext := strings.TrimPrefix(strings.ToLower(path.Ext(f.Name)), ".")
		// Channel files keep the team's permissions; the web client posts them
		// with service "teams" and neither a scope nor a share.
		var scope, shareURL, shareID any = "SpecificPeople", f.ShareURL, f.ShareID
		service := "p2p"
		if f.InChannel {
			scope, shareURL, shareID, service = nil, nil, nil, "teams"
		}
		cards[i] = map[string]any{
			"@type":             "http://schema.skype.com/File",
			"version":           2,
			"id":                f.UniqueID,
			"itemid":            f.UniqueID,
			"fileName":          f.Name,
			"title":             f.Name,
			"fileType":          ext,
			"type":              ext,
			"state":             "active",
			"baseUrl":           f.SiteURL,
			"objectUrl":         f.WebURL,
			"providerData":      "",
			"botFileProperties": map[string]any{},
			"permissionScope":   scope,
			"fileInfo": map[string]any{
				"fileUrl":           f.WebURL,
				"siteUrl":           f.SiteURL,
				"serverRelativeUrl": "",
				"shareUrl":          shareURL,
				"shareId":           shareID,
			},
			"fileChicletState": map[string]any{"serviceName": service, "state": "active"},
			"filePreview":      map[string]any{"previewUrl": "", "previewHeight": 0, "previewWidth": 0},
			"sharepointIds":    map[string]any{"listItemUniqueId": f.UniqueID, "siteId": f.SiteID},
		}
	}
	data, _ := json.Marshal(cards)
	return string(data)
}
