'use strict'
const { Buffer } = require('buffer')
const { timingSafeEqual } = require('crypto')

function bufferEq (a, b) {
  if (!Buffer.isBuffer(a) || !Buffer.isBuffer(b)) return false
  if (a.length !== b.length) return false
  return timingSafeEqual(a, b)
}

const origBufEqual = Buffer.prototype.equal
bufferEq.install = function () {
  Buffer.prototype.equal = function equal (that) { return bufferEq(this, that) }
}
bufferEq.restore = function () {
  Buffer.prototype.equal = origBufEqual
}

module.exports = bufferEq
