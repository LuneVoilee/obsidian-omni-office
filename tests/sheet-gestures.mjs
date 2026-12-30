import assert from "node:assert/strict";

export async function checkSheetGestures(page, cell, input, inline) {
  const near = (a, b) => assert.ok(Math.abs(a - b) < 0.5, `${a} vs ${b}`);
  const cursor = () => cell(0, 0).evaluate(el => getComputedStyle(el).cursor);
  for (const field of [inline, input]) {
    await cell(6, 3).click();
    if (field === inline) await page.keyboard.type("=sum");
    else await input.fill("=sum");
    await field.press("Enter");
    assert.equal(await field.inputValue(), "=SUM()");
    assert.equal(await field.evaluate(el => el.selectionStart), 5);
    assert.equal(await cursor(), "crosshair");
    await cell(0, 0).click();
    assert.equal(await field.inputValue(), "=SUM(A1)");
    assert.equal(await cursor(), "crosshair");
    await field.press("Escape");
    assert.notEqual(await cursor(), "crosshair");
  }
  for (const axis of ["col", "row"]) {
    const column = axis === "col", dim = column ? "width" : "height";
    const handle = page.locator(`.sheet-${axis}-resizer`).first();
    const guide = page.locator(`.omni-${axis}-guide`);
    const before = (await cell(0, 0).boundingBox())[dim];
    for (const cancel of [true, false]) {
      const box = await handle.boundingBox();
      const x = box.x + box.width / 2 - (column ? 1 : 0), y = box.y + box.height / 2 - (column ? 0 : 1);
      await page.mouse.move(x, y);
      await page.mouse.down();
      await page.mouse.move(x + (column ? 40 : 0), y + (column ? 0 : 40), { steps: 4 });
      const live = await cell(0, 0).boundingBox();
      near(live[dim], before + 40);
      const bounds = await guide.boundingBox();
      near(bounds[dim], live[dim]);
      near(column ? bounds.x : bounds.y, column ? live.x : live.y);
      assert.deepEqual(await guide.evaluate((el, col) => {
        const css = getComputedStyle(el);
        return col ? [css.borderLeftStyle, css.borderRightStyle] : [css.borderTopStyle, css.borderBottomStyle];
      }, column), ["dashed", "dashed"]);
      if (cancel) await page.keyboard.press("Escape");
      await page.mouse.up();
      assert.equal(await guide.count(), 0);
      near((await cell(0, 0).boundingBox())[dim], cancel ? before : before + 40);
    }
    await page.evaluate(() => view.onUndo());
    near((await cell(0, 0).boundingBox())[dim], before);
  }
}
