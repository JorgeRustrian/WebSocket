const { DataTypes } = require('sequelize');
const { sequelize } = require('./index');

const MyFriend = sequelize.define('MyFriend', {
  id: {
    type: DataTypes.INTEGER,
    primaryKey: true,
    autoIncrement: true,
  },
  name: {
    type: DataTypes.STRING(100),
    allowNull: false,
  },
  gender: {
    type: DataTypes.STRING(20),
    allowNull: false,
  },
}, {
  tableName: 'my_friends',
  timestamps: false,
});

module.exports = MyFriend;
