<?php

declare(strict_types=1);

namespace EasyExcel\Compat\RichText;

use EasyExcel\Compat\Style\Font;

/** Rich text without formatting of its own; {@see Run} adds a font. */
class TextElement implements ITextElement
{
    public function __construct(private string $text = '')
    {
    }

    public function getText(): string
    {
        return $this->text;
    }

    public function setText(string $text): static
    {
        $this->text = $text;

        return $this;
    }

    public function getFont(): ?Font
    {
        return null;
    }

    public function getHashCode(): string
    {
        return \md5($this->text . static::class);
    }

    /** @internal @return array{text: string, font?: array<string, mixed>} */
    public function toRunSpec(): array
    {
        return ['text' => $this->text];
    }
}
