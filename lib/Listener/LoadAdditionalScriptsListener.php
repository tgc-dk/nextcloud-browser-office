<?php

declare(strict_types=1);

namespace OCA\BrowserOffice\Listener;

use OCA\Files\Event\LoadAdditionalScriptsEvent;
use OCA\BrowserOffice\AppInfo\Application;
use OCP\EventDispatcher\Event;
use OCP\EventDispatcher\IEventListener;
use OCP\Util;

/**
 * Loads the script that registers the file actions in the Files app.
 *
 * @template-implements IEventListener<LoadAdditionalScriptsEvent>
 */
class LoadAdditionalScriptsListener implements IEventListener {
	public function handle(Event $event): void {
		if (!$event instanceof LoadAdditionalScriptsEvent) {
			return;
		}
		Util::addInitScript(Application::APP_ID, 'browser_office-files');
	}
}
