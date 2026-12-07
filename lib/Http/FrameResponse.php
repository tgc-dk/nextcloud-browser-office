<?php

declare(strict_types=1);

namespace OCA\BrowserOffice\Http;

use OCP\AppFramework\Http;
use OCP\AppFramework\Http\Response;

/**
 * The frame page in which rendered documents are displayed.
 *
 * Rendered documents contain inline scripts and styles, which Nextcloud's
 * nonce-based Content-Security-Policy blocks. Documents are therefore shown
 * in this frame, which has its own policy:
 *
 * - `sandbox allow-scripts` without `allow-same-origin` gives the frame an
 *   opaque origin. A document cannot access the Nextcloud session, cookies
 *   or API.
 * - `default-src 'none'` without `connect-src` blocks all network access. A
 *   document cannot load remote resources or send data anywhere.
 *
 * The policy does not cover WebRTC: Chromium 158 rejects the `webrtc`
 * directive as unrecognized. The frame script (src/frame.ts) removes the
 * WebRTC API from each document instead.
 *
 * The frame communicates with the editor page only through a MessagePort.
 */
class FrameResponse extends Response {
	private const POLICY = "default-src 'none'; "
		. "script-src 'unsafe-inline'; "
		. "style-src 'unsafe-inline'; "
		. 'img-src data: blob:; '
		. 'font-src data:; '
		. 'media-src data: blob:; '
		. "frame-ancestors 'self'; "
		. "form-action 'none'; "
		. "base-uri 'none'; "
		. 'sandbox allow-scripts';

	/**
	 * @param string $script JavaScript that runs in the frame
	 * @param string $bridge JavaScript that the frame appends to each document
	 */
	public function __construct(
		private string $script,
		private string $bridge,
	) {
		parent::__construct(Http::STATUS_OK);
		$this->addHeader('Content-Type', 'text/html; charset=utf-8');
		// An explicit header overrides the policy built by the CSP middleware.
		$this->addHeader('Content-Security-Policy', self::POLICY);
		$this->addHeader('Referrer-Policy', 'no-referrer');
		$this->cacheFor(0);
	}

	public function render(): string {
		// Both scripts are build output of this app. They are inlined so that
		// script-src needs no origin. Escaping `</script` prevents the content
		// from closing its element and leaves the JavaScript valid.
		$script = str_ireplace('</script', '<\/script', $this->script);
		$bridge = str_ireplace('</script', '<\/script', $this->bridge);
		return <<<HTML
			<!doctype html>
			<html>
			<head>
			<meta charset="utf-8">
			<meta name="viewport" content="width=device-width, initial-scale=1">
			<style>
			html, body { margin: 0; height: 100%; overflow: hidden; background: transparent; }
			iframe { display: block; border: 0; width: 100%; height: 100%; }
			</style>
			</head>
			<body>
			<script type="text/plain" id="browser-office-bridge">{$bridge}</script>
			<script>{$script}</script>
			</body>
			</html>
			HTML;
	}
}
