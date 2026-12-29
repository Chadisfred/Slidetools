// The check of our PowerPoint calls against Microsoft's list (tests/office-api.js) has to catch planted mistakes.
const check = require('../office-api.js');

module.exports = [
  {
    name: 'planted mistakes in PowerPoint calls are caught, correct calls are not',
    async run(t) {
      const { problems } = check({ 'js/sample.js': `(function () { var ST = window.ST;
ST.run(function (context) { var s = context.presentation.getSelectedShapes(); s.load("items/id,items/left");
s.load("items/id,items/colour");
s.items[0].widht = 3;
s.items[0].left = "3";
s.items[0].left = 3; });
function read(context, shape) {
shape.load("nmae"); shape.load("name");
context.presentation.foo(); }
ST.withSelection(["name", "hieght"], function (context, shapes) { shapes[0].fill.setSolidColor("#000000"); });
}());` });
      t.eq(problems.map(p => +p.match(/:(\d+)/)[1]).sort((a, b) => a - b), [3, 4, 5, 8, 9, 10], 'lines with a mistake\n      ' + problems.join('\n      '));
    }
  }
];
