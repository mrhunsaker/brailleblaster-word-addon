# Mathematics

The supported authoring path is native Word equations encoded as Office Math Markup Language (OMML).

## Authoring requirements

Use Word's built-in equation editor to create equations. Keep the equation in the document's normal text flow. Do not use:
- screenshots or raster equation images;
- floating pictures;
- text boxes containing typed equations;
- SmartArt or drawing objects as equation substitutes.

These visual substitutes are not equivalent to structured mathematical content. They can be inaccessible to downstream conversion and cannot be reliably translated as mathematical notation.

## Tested equation forms

The current Pandoc DOCX fixture covers eight OMML forms:

1. fraction;
2. square root;
3. superscript;
4. matrix;
5. cases expression;
6. integral;
7. summation;
8. accented Greek symbol.

The test asserts that Pandoc creates Math AST nodes for all eight forms. A further test invokes the pinned production `bbx.lua` writer and checks that the equations become MathML inline nodes in BBX.

## What the tests do not prove

The tests do not execute BrailleBlaster's Kotlin `FixMathML` stage or the downstream MathCAT/Liblouis braille math translation. A successful Pandoc/BBX writer test does not prove that the final braille math is correct, that every equation construct is supported, or that all notation conventions are appropriate for the target code.

## Review procedure

For publication:
1. inspect the equation in Word;
2. confirm it is a native equation object, not an image;
3. import the DOCX into the target BrailleBlaster build;
4. inspect the generated MathML and any diagnostics;
5. review the translated braille math with a qualified reviewer and the applicable math code;
6. test round-trip save/reopen behavior.

Expand the test fixture when new equation constructs become part of the supported authoring contract.
