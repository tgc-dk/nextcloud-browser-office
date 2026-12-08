<?php

declare(strict_types=1);

namespace OCA\BrowserOffice\Controller;

use OCA\BrowserOffice\AppInfo\Application;
use OCA\BrowserOffice\Http\FrameResponse;
use OCP\AppFramework\Controller;
use OCP\AppFramework\Http;
use OCP\AppFramework\Http\Attribute\FrontpageRoute;
use OCP\AppFramework\Http\Attribute\NoAdminRequired;
use OCP\AppFramework\Http\Attribute\NoCSRFRequired;
use OCP\AppFramework\Http\ContentSecurityPolicy;
use OCP\AppFramework\Http\Response;
use OCP\AppFramework\Http\TemplateResponse;
use OCP\AppFramework\Services\IInitialState;
use OCP\Config\IUserConfig;
use OCP\Files\File;
use OCP\Files\IRootFolder;
use OCP\IRequest;
use OCP\Util;

class PageController extends Controller {
	public function __construct(
		IRequest $request,
		private IRootFolder $rootFolder,
		private IInitialState $initialState,
		private IUserConfig $userConfig,
		private ?string $userId,
	) {
		parent::__construct(Application::APP_ID, $request);
	}

	/**
	 * Renders the editor page for one file of the current user.
	 *
	 * Only file metadata is passed to the page. The page reads and writes the
	 * content over WebDAV, so permissions, versioning, locking and encryption
	 * apply as for any other client.
	 */
	#[NoAdminRequired]
	#[NoCSRFRequired]
	#[FrontpageRoute(verb: 'GET', url: '/edit/{fileId}')]
	public function edit(int $fileId): TemplateResponse {
		$userFolder = $this->rootFolder->getUserFolder((string)$this->userId);
		$node = $userFolder->getFirstNodeById($fileId);
		if (!$node instanceof File || !$node->isReadable()) {
			$response = new TemplateResponse('core', '404', [], TemplateResponse::RENDER_AS_GUEST);
			$response->setStatus(Http::STATUS_NOT_FOUND);
			return $response;
		}

		$path = $userFolder->getRelativePath($node->getPath());
		$this->initialState->provideInitialState('file', [
			'id' => $node->getId(),
			'name' => $node->getName(),
			'path' => $path,
			'mime' => $node->getMimeType(),
			'size' => $node->getSize(),
			'writable' => $node->isUpdateable(),
		]);
		$this->initialState->provideInitialState('hideEditWarning', $this->userConfig->getValueBool(
			(string)$this->userId,
			Application::APP_ID,
			SettingsController::HIDE_EDIT_WARNING,
		));

		Util::addScript(Application::APP_ID, 'browser_office-editor');
		Util::addStyle(Application::APP_ID, 'editor');

		$response = new TemplateResponse(Application::APP_ID, 'main', [
			'pageTitle' => $node->getName(),
		]);
		$policy = new ContentSecurityPolicy();
		// Required to run the engine, a WebAssembly module.
		$policy->allowEvalWasm();
		$policy->addAllowedFrameDomain("'self'");
		$response->setContentSecurityPolicy($policy);
		return $response;
	}

	/**
	 * Serves the sandboxed frame that displays a document. The response
	 * contains no user data; the editor page sends the rendered document over
	 * a MessagePort. See FrameResponse for the rationale.
	 */
	#[NoAdminRequired]
	#[NoCSRFRequired]
	#[FrontpageRoute(verb: 'GET', url: '/frame')]
	public function frame(): Response {
		$js = __DIR__ . '/../../js/';
		return new FrameResponse(
			(string)file_get_contents($js . 'browser_office-frame.js'),
			(string)file_get_contents($js . 'browser_office-bridge.js'),
		);
	}
}
