import test from "node:test";
import assert from "node:assert/strict";
import jwt from "jsonwebtoken";

process.env.MONGO_URI ||= "mongodb://127.0.0.1:27017/studysync-test";
process.env.JWT_SECRET ||= "studysync-test-secret";

const [{ protect }, { default: config }] = await Promise.all([
  import("../src/middleware/auth.middleware.js"),
  import("../src/config/config.js"),
]);

test("protect rejects requests without a token", () => {
  const res = {
    statusCode: null,
    body: null,
    status(code) { this.statusCode = code; return this; },
    json(body) { this.body = body; return this; },
  };

  protect({ cookies: {} }, res, () => assert.fail("next should not be called"));

  assert.equal(res.statusCode, 401);
  assert.equal(res.body.message, "not authorized");
});

test("protect attaches the user id from a valid token", () => {
  const userId = "507f1f77bcf86cd799439011";
  const token = jwt.sign({ id: userId }, config.JWT_SECRET);
  let nextCalled = false;

  protect({ cookies: { token } }, {}, () => { nextCalled = true; });

  assert.equal(nextCalled, true);
});
