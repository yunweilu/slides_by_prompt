# Editing IguanaTex equations from an AI assistant

Instructions for an assistant running inside PowerPoint (e.g. Claude in PowerPoint, using Office.js).
The IguanaTex add-in with automatic update must be loaded in desktop PowerPoint; it does the LaTeX compilation.

IguanaTex stores each equation's LaTeX in a shape tag named `LATEXADDIN`. When that text changes,
IguanaTex recompiles the picture automatically as soon as the shape is selected.

## Change an existing equation

1. Read the shape's `LATEXADDIN` tag. It is usually a full LaTeX document; change only the math and keep the preamble.
2. Write the new text to `LATEXADDIN`, and set tag `IGUANATEXSTATUS` to `pending`.
3. Select the shape. IguanaTex replaces the picture, keeping its position, scale and animations.

For a vector ("Shape") equation, which is a group, edit the group's tag.

## Add a new equation

Add any shape (e.g. a small rectangle) where the equation's top-left corner should be, then give it the tags
`LATEXADDIN` (e.g. `$E=mc^2$`; a full document is also fine) and `IGUANATEXSTATUS` = `pending`, and select it.
IguanaTex replaces it with the rendered equation. Optional tag: `IGUANATEXSIZE` (font size in points, default 20).

## Check the result

A few seconds later, read the tags of the selected shape (IguanaTex selects the new picture):

- `IGUANATEXSTATUS` = `ok`: done.
- `IGUANATEXSTATUS` = `error`: the old picture was kept; `IGUANATEXERROR` holds the LaTeX error. Fix the source and repeat.
- still `pending`: IguanaTex has not run yet (it may still be compiling, or automatic update is switched off).

Do not change any other IguanaTex tags.

## Office.js example

```js
await PowerPoint.run(async (context) => {
  const shape = context.presentation.getSelectedShapes().getItemAt(0);
  const src = shape.tags.getItem("LATEXADDIN");
  src.load("value");
  shape.load("id");
  await context.sync();
  shape.tags.add("LATEXADDIN", src.value.replace("a=b", "a=b=c"));
  shape.tags.add("IGUANATEXSTATUS", "pending");
  context.presentation.setSelectedShapes([shape.id]);
  await context.sync();
});
```
