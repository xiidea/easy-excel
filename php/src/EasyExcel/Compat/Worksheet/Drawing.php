<?php

declare(strict_types=1);

namespace EasyExcel\Compat\Worksheet;

use EasyExcel\Compat\Exception;
use EasyExcel\Native;

/**
 * Image drawing, PhpSpreadsheet style: configure, then attach with
 * setWorksheet() (which sends it to the extension).
 */
class Drawing extends BaseDrawing
{
    private string $path = '';

    public function setPath(string $path, bool $verifyFile = true): static
    {
        if ($verifyFile && !\is_file($path)) {
            throw new Exception("File $path not found!");
        }
        $this->path = $path;
        $this->digest = null;

        return $this;
    }

    public function getPath(): string
    {
        return $this->path;
    }

    public function setWorksheet(?Worksheet $worksheet, bool $overrideOld = false): static
    {
        if ($worksheet === null) {
            return $this;
        }
        if ($this->path === '') {
            throw new Exception('easy-excel: set the drawing path before attaching it to a worksheet');
        }
        $this->worksheet = $worksheet;

        // Track the drawing in PHP side so HTML writer can fetch it
        $worksheet->addDrawing($this);
        $this->send();

        return $this;
    }

    /** @var array<string, mixed>|null what the extension holds, to notice later changes */
    private ?array $sent = null;

    /** Digest of the file at $path; null until needed. */
    private ?string $digest = null;

    /**
     * @internal a picture the loaded file already carries
     *
     * @param array<string, mixed> $image
     */
    public static function existing(Worksheet $worksheet, string $path, array $image): self
    {
        $drawing = new self();
        $drawing->path = $path;
        $drawing->worksheet = $worksheet;
        $drawing->name = $image['name'];
        $drawing->description = $image['description'];
        $drawing->coordinates = $drawing->sentCell = $image['cell'];
        $drawing->offsetX = $image['offsetX'];
        $drawing->offsetY = $image['offsetY'];
        $drawing->width = $image['width'];
        $drawing->height = $image['height'];
        $drawing->sent = $drawing->state();

        return $drawing;
    }

    /** @internal */
    public function send(): void
    {
        $worksheet = $this->worksheet ?? throw new Exception('easy-excel: the drawing is not on a worksheet');
        Native::addImage($worksheet->getParent()->getHandle(), $worksheet->getTitle(), $this->coordinates, ['path' => $this->path] + $this->spec());
        $this->sentCell = $this->coordinates;
        $this->sent = $this->state();
    }

    /** @internal whether it was modified since it was sent or loaded */
    public function isChanged(): bool
    {
        return $this->sentCell !== $this->coordinates || $this->sent !== $this->state();
    }

    /** @return array<string, mixed> */
    private function spec(): array
    {
        return [
            'name' => $this->name,
            'description' => $this->description,
            'offsetX' => $this->offsetX,
            'offsetY' => $this->offsetY,
            'width' => $this->width,
            'height' => $this->height,
        ];
    }

    /** @return array<string, mixed> the picture itself counts, not the path it was read from */
    private function state(): array
    {
        $this->digest ??= (\is_file($this->path) ? \md5_file($this->path) : false) ?: $this->path;

        return ['digest' => $this->digest] + $this->spec();
    }
}
