<?php

declare(strict_types=1);

namespace EasyExcel\Compat\RichText;

use EasyExcel\Compat\Style\Font;

interface ITextElement
{
    public function getText(): string;

    public function setText(string $text): self;

    public function getFont(): ?Font;

    public function getHashCode(): string;
}
