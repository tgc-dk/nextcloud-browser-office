<?php

declare(strict_types=1);

namespace OCA\BrowserOffice\Controller;

use OCA\BrowserOffice\AppInfo\Application;
use OCP\AppFramework\Controller;
use OCP\AppFramework\Http\Attribute\FrontpageRoute;
use OCP\AppFramework\Http\Attribute\NoAdminRequired;
use OCP\AppFramework\Http\JSONResponse;
use OCP\Config\IUserConfig;
use OCP\IRequest;

class SettingsController extends Controller {
	/** User preference: do not show the warning before editing starts. */
	public const HIDE_EDIT_WARNING = 'hide_edit_warning';

	public function __construct(
		IRequest $request,
		private IUserConfig $userConfig,
		private ?string $userId,
	) {
		parent::__construct(Application::APP_ID, $request);
	}

	/**
	 * Stores that the current user does not want to see the warning that is
	 * shown before editing starts.
	 */
	#[NoAdminRequired]
	#[FrontpageRoute(verb: 'POST', url: '/settings/hide-edit-warning')]
	public function hideEditWarning(): JSONResponse {
		$this->userConfig->setValueBool((string)$this->userId, Application::APP_ID, self::HIDE_EDIT_WARNING, true);
		return new JSONResponse([]);
	}
}
